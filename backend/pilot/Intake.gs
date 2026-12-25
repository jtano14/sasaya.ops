/**
 * SASAYA incoming document pilot. Add as a separate Apps Script file, Intake.gs.
 * Enable advanced Drive API v3 and Gmail API v1 in Services.
 * Set INTAKE_SENDER locally in Script Properties. No private identifiers in source.
 * Run setupSasayaIntake, runSasayaIntake, verifySasayaIntake, then enableSasayaIntake.
 * Review only: never writes utility/invoice/payment ledgers or sends email.
 */
const INTAKE_LABEL_='SASAYA Intake', INTAKE_DONE_='SASAYA-OCR-Scanned';
const INTAKE_QUERY_='{subject:Bamboo subject:Choko subject:Hikari subject:バンブー subject:長光 subject:光}';
const INTAKE_HEADERS_=['sha256','received_jst','sender','subject','property_candidate','document_type','subject_month_hint','original_name','original_drive_url','ocr_drive_url','ocr_candidates_json','status','review_note','source_message_id'];
function intakeOwner_(event){
  if(!event)return assertOwner_();
  const p=PropertiesService.getScriptProperties(), effective=String(Session.getEffectiveUser().getEmail()||'').toLowerCase(), active=String(Session.getActiveUser().getEmail()||'').toLowerCase();
  if(!effective||effective!==OWNER.toLowerCase()||(active&&active!==effective)||String(event.triggerUid||'')!==p.getProperty('INTAKE_TRIGGER_UID')||p.getProperty('INTAKE_ENABLED')!=='TRUE')throw new Error('Intake trigger authorization failed.');
  return effective;
}
function intakePrivate_(f,actor){
  const owner=f.getOwner();
  if(f.isTrashed()||!owner||String(owner.getEmail()).toLowerCase()!==actor||f.getSharingAccess()!==DriveApp.Access.PRIVATE||[...f.getEditors(),...f.getViewers()].some(u=>String(u.getEmail()).toLowerCase()!==actor))throw new Error('Intake storage must be owner-only.');
  return f;
}
function intakeFolder_(parent,name,actor){
  const it=parent.getFoldersByName(name);
  if(!it.hasNext())return intakePrivate_(parent.createFolder(name),actor);
  const f=intakePrivate_(it.next(),actor);if(it.hasNext())throw new Error('Duplicate intake folder.');return f;
}
function intakeContext_(actor,create){
  const p=PropertiesService.getScriptProperties(), sender=String(p.getProperty('INTAKE_SENDER')||'').trim().toLowerCase();
  if(!/^[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}$/.test(sender))throw new Error('Set INTAKE_SENDER to the approved sender address.');
  if(p.getProperty('REVIEW_TENANTS_ENABLED')!=='TRUE')throw new Error('Private review gate disabled.');
  const id=p.getProperty('REVIEW_DB_ID'), rootId=p.getProperty('ROOT_ID');
  if(!id||!rootId||id===p.getProperty('DB_ID'))throw new Error('Review database and archive IDs required.');
  intakePrivate_(DriveApp.getFileById(id),actor);
  const root=intakePrivate_(DriveApp.getFolderById(rootId),actor);
  if(root.getName()!=='SASAYA Operations Center - PILOT')throw new Error('Wrong archive root.');
  const db=SpreadsheetApp.openById(id), settings=db.getSheetByName('Settings');
  if(!settings||settings.getLastRow()>100)throw new Error('Review settings unavailable.');
  const rows=settings.getRange(1,1,settings.getLastRow(),2).getDisplayValues();
  if(rows[0][0]!=='key'||rows[0][1]!=='value')throw new Error('Settings schema mismatch.');
  const s={};for(const r of rows.slice(1)){const k=r[0].trim();if(!k)continue;if(Object.prototype.hasOwnProperty.call(s,k))throw new Error('Duplicate review setting.');s[k]=r[1].trim().toLowerCase();}
  if(s.environment!=='migration_review'||s.issue_enabled!=='false'||s.email_enabled!=='false')throw new Error('Review safeguards not confirmed.');
  let sh=db.getSheetByName('REVIEW_Intake');
  if(!sh&&create){sh=db.insertSheet('REVIEW_Intake');sh.getRange(1,1,1,INTAKE_HEADERS_.length).setValues([INTAKE_HEADERS_]).setFontWeight('bold').setBackground('#245647').setFontColor('#ffffff').setWrap(true);sh.setFrozenRows(1);sh.setColumnWidths(1,INTAKE_HEADERS_.length,145);sh.setColumnWidth(11,330);sh.setColumnWidth(13,330);}
  if(!sh||sh.getLastRow()<1||JSON.stringify(sh.getRange(1,1,1,INTAKE_HEADERS_.length).getDisplayValues()[0])!==JSON.stringify(INTAKE_HEADERS_))throw new Error('Intake sheet missing or schema changed.');
  return {p,sender,root,sh,actor};
}
function intakeLabels_(create){
  const labels=(Gmail.Users.Labels.list('me')||{}).labels||[];
  const get=name=>{const old=labels.find(x=>x.name===name);if(old)return old.id;if(!create)throw new Error('Run setupSasayaIntake.');return Gmail.Users.Labels.create({name,labelListVisibility:'labelShow',messageListVisibility:'show'},'me').id;};
  return {inbox:get(INTAKE_LABEL_),done:get(INTAKE_DONE_)};
}
function setupSasayaIntake(){
  const actor=assertOwner_(), lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    const c=intakeContext_(actor,true), labels=intakeLabels_(true);
    const filters=(Gmail.Users.Settings.Filters.list('me')||{}).filter||[];
    const criteria={from:c.sender,hasAttachment:true,query:INTAKE_QUERY_};
    const matches=filters.filter(f=>f.criteria&&f.criteria.from===criteria.from&&f.criteria.hasAttachment===true&&f.criteria.query===criteria.query);
    const good=f=>(f.action?.addLabelIds||[]).includes(labels.inbox)&&(f.action?.removeLabelIds||[]).includes('SPAM')&&!f.action?.forward;
    if(matches.length&&!matches.some(good))throw new Error('Matching Gmail filter exists with different actions. Review manually.');
    if(!matches.some(good))Gmail.Users.Settings.Filters.create({criteria,action:{addLabelIds:[labels.inbox],removeLabelIds:['SPAM']}},'me');
    if(!c.p.getProperty('INTAKE_START_DATE'))c.p.setProperty('INTAKE_START_DATE',Utilities.formatDate(new Date(Date.now()-86400000),'Asia/Tokyo','yyyy/MM/dd'));
    console.log('Intake review sheet and sender-specific Gmail filter ready. No trigger installed.');
  }finally{lock.releaseLock();}
}
function intakeClassify_(subject){
  const t=String(subject).normalize('NFKC');
  const properties=[['BAMBOO',/bamboo|バンブー/i],['CHOKO',/choko|長光/i],['HIKARI',/hikari|光ビル/i]].filter(x=>x[1].test(t));
  const types=[['UTILITIES',/utilit|電気|水道|光熱/i],['PAYMENTS',/payment|remittance|入金|振込/i],['CONTRACT',/contract|契約/i],['DEPARTURE',/departure|move.?out|退去/i],['REGISTRATION',/registration|move.?in|入居|登録/i]].filter(x=>x[1].test(t));
  const dates=[...t.matchAll(/\b(20\d{2})[-/ .](0?[1-9]|1[0-2])\b/g)].map(x=>x[1]+'-'+x[2].padStart(2,'0'));
  return {property:properties.length===1?properties[0][0]:'Unclassified',type:types.length===1?types[0][0]:'UNCLASSIFIED',hint:new Set(dates).size===1?dates[0]:''};
}
function intakeExtract_(text,type){
  if(type!=='UTILITIES')return {note:'Manual review: OCR text only; no automatic bank matching or posting.'};
  const normalized=String(text).normalize('NFKC').replace(/稅/g,'税');
  const t=normalized.replace(/[ \t\r\n]/g,'');
  // Use independently labelled fields only. Never infer amounts from arbitrary numbers.
  const nums=(s,re)=>[...s.matchAll(re)].map(m=>Number(m[1].replace(/,/g,''))).filter(n=>Number.isSafeInteger(n)&&n>=0);
  const dates=(s,re)=>[...s.matchAll(re)].map(m=>m[1]+'-'+m[2].padStart(2,'0')+'-'+m[3].padStart(2,'0')).filter(v=>stage08Date_(v));
  const blocks=t.split(/(?=大阪ガス電気ご使用量のお知らせ)/).filter(s=>/電気ご使用量のお知らせ/.test(s));
  const read=s=>{
    const gross=nums(s,/請求金額([0-9][0-9,]*)円/g),tax=nums(s,/内消費税([0-9][0-9,]*)円/g);
    const months=[...s.matchAll(/(20\d{2})年(0?[1-9]|1[0-2])月分/g)].map(m=>m[1]+'-'+m[2].padStart(2,'0'));
    const starts=dates(s,/電気ご使用期間(?:\([^)]*\))?(20\d{2})年(\d{1,2})月(\d{1,2})日[〜~～]/g);
    const ends=dates(s,/[〜~～-](20\d{2})年(\d{1,2})月(\d{1,2})日/g);
    const usage=nums(s,/電気ご使用量(?:\([^)]*\))?([0-9][0-9,]*)kWh/gi);
    const uniq=a=>[...new Set(a)],one=a=>uniq(a).length===1?uniq(a)[0]:null;
    const general=/ベースプラン/.test(s),low=/動力用プラン/.test(s);
    return {type:general!==low?(general?'POWER_GENERAL':'POWER_LOW'):null,supplierMonth:one(months),start:one(starts),end:one(ends),gross:one(gross),printedTax:one(tax),usageKwh:one(usage)};
  };
  // OCR may read a multi-column form out of order. Expose repeated exact
  // whole-yen lines as evidence only; never assign them to a meter or total.
  const amounts=new Map();
  for(const line of normalized.split(/\r?\n/)){
    const m=line.trim().match(/^([0-9][0-9,]*)\s*円$/);
    if(!m)continue;
    const n=Number(m[1].replace(/,/g,''));if(Number.isSafeInteger(n))amounts.set(n,(amounts.get(n)||0)+1);
  }
  const repeatedWholeYen=[...amounts.entries()].filter(x=>x[1]>1).map(([yen,occurrences])=>({yen,occurrences}));
  const warnings=[];
  for(const m of normalized.matchAll(/(20\d{2})年(\d{1,2})月(\d{1,2})日\s*\((\d{1,3})日間\)/g)){
    const end=m[1]+'-'+m[2].padStart(2,'0')+'-'+m[3].padStart(2,'0');
    if(!stage08Date_(end))warnings.push('Invalid OCR period-end date.');
    const before=normalized.slice(Math.max(0,m.index-100),m.index);
    const starts=[...before.matchAll(/(20\d{2})年(\d{1,2})月(\d{1,2})日\s*[~〜～-]/g)];
    if(starts.length){const x=starts[starts.length-1];const start=x[1]+'-'+x[2].padStart(2,'0')+'-'+x[3].padStart(2,'0');
      if(!stage08Date_(start)||!stage08Date_(end)||Math.round((Date.parse(end)-Date.parse(start))/86400000)+1!==Number(m[4]))warnings.push('OCR service dates conflict with printed day count; check original.');}
  }
  return {note:'Unverified OCR candidates only. Multi-column layout may scramble labels. Repeated whole-yen lines are evidence, not assigned charges. Compare each notice to original.',notices:blocks.map(read),grossTokens:nums(t,/請求金額([0-9][0-9,]*)円/g),taxTokens:nums(t,/内消費税([0-9][0-9,]*)円/g),repeatedWholeYen,warnings:[...new Set(warnings)]};
}
function intakeCell_(v){return typeof v==='string'&&/^[=+\-@\t\r]/.test(v)?"'"+v:v;}
function intakeHash_(blob){return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,blob.getBytes()).map(x=>('0'+((x+256)%256).toString(16)).slice(-2)).join('');}
function intakeExistingFile_(folder,name,actor){
  const files=folder.getFilesByName(name);if(!files.hasNext())return null;
  const f=intakePrivate_(files.next(),actor);if(files.hasNext())throw new Error('Duplicate stored intake file.');return f;
}
function intakeProcess_(event){
  const actor=intakeOwner_(event),lock=LockService.getScriptLock();if(!lock.tryLock(1000))return {busy:true};
  try{
    const c=intakeContext_(actor,false), labels=intakeLabels_(false), base=intakeFolder_(c.root,'08 Incoming Documents',actor);
    const start=c.p.getProperty('INTAKE_START_DATE');if(!/^20\d\d\/\d\d\/\d\d$/.test(start||''))throw new Error('Intake start date missing.');
    const epoch=Math.floor(Date.parse(start.replace(/\//g,'-')+'T00:00:00+09:00')/1000);
    if(!Number.isFinite(epoch))throw new Error('Invalid intake start date.');
    const q='after:'+epoch+' from:'+c.sender+' has:attachment -in:spam -in:trash';
    const found=(Gmail.Users.Messages.list('me',{labelIds:[labels.inbox],q:q+' -label:"'+INTAKE_DONE_+'"',maxResults:10})||{}).messages||[];
    const rows=c.sh.getLastRow()>1?c.sh.getRange(2,1,c.sh.getLastRow()-1,1).getDisplayValues():[],seen=new Set(rows.flat());
    let saved=0,duplicates=0,errors=0,processed=0;
    const started=Date.now();
    for(const item of found){
      if(Date.now()-started>150000)break;
      const metadata=Gmail.Users.Messages.get('me',item.id,{format:'metadata'});
      if((metadata.labelIds||[]).some(x=>x==='SPAM'||x==='TRASH'||x===labels.done))continue;
      const msg=GmailApp.getMessageById(item.id), from=msg.getFrom().trim().toLowerCase();
      const email=(from.match(/<([^<>]+)>\s*$/)||[])[1]||from;
      if(email!==c.sender)continue;
      const subject=msg.getSubject(), cls=intakeClassify_(subject), attachments=msg.getAttachments({includeInlineImages:false,includeAttachments:true});
      let complete=true;
      for(const a of attachments){
        if(Date.now()-started>150000){complete=false;break;}
        if(!/^(application\/pdf|image\/(jpeg|png|gif|bmp))$/i.test(a.getContentType())){complete=false;errors++;continue;}
        if(a.getBytes().length>10000000){complete=false;errors++;continue;}
        const hash=intakeHash_(a);if(seen.has(hash)){duplicates++;continue;}
        const propFolder=intakeFolder_(base,cls.property,actor), originalFolder=intakeFolder_(propFolder,'Originals - Pending Review',actor), ocrFolder=intakeFolder_(propFolder,'OCR - Pending Review',actor);
        const extension={'application/pdf':'.pdf','image/jpeg':'.jpg','image/png':'.png','image/gif':'.gif','image/bmp':'.bmp'}[a.getContentType().toLowerCase()];
        const originalName=hash+extension, docName=hash+' OCR';
        let original=intakeExistingFile_(originalFolder,originalName,actor);
        if(!original)original=intakePrivate_(originalFolder.createFile(a.copyBlob().setName(originalName)),actor);
        if(intakeHash_(original.getBlob())!==hash)throw new Error('Stored original hash mismatch.');
        let doc=null,result={},status='OCR_PENDING_REVIEW',note='No ledger changes. Verify original and all extracted fields.';
        try{
          if(a.getBytes().length>2000000)throw new Error('OCR size limit.');
          doc=intakeExistingFile_(ocrFolder,docName,actor);
          if(!doc){const d=Drive.Files.create({name:docName,mimeType:'application/vnd.google-apps.document',parents:[ocrFolder.getId()]},a.copyBlob(),{ocrLanguage:'ja',fields:'id'});doc=intakePrivate_(DriveApp.getFileById(d.id),actor);}
          const body=intakeReadText_(doc);
          result=intakeExtract_(body,cls.type);
        }catch(e){status='OCR_ERROR_REVIEW';note='OCR read/extraction failed. Original retained; retry permitted.';console.warn('OCR read/extraction: '+String(e.message||e).slice(0,300));errors++;}
        const json=JSON.stringify(result);if(json.length>40000){status='OCR_ERROR_REVIEW';note='Candidate output too large. Review the OCR document directly.';}
        c.sh.appendRow([hash,Utilities.formatDate(msg.getDate(),'Asia/Tokyo','yyyy-MM-dd HH:mm:ss'),email,subject,cls.property,cls.type,cls.hint,a.getName(),original.getUrl(),doc?doc.getUrl():'',json.length<=40000?json:'',status,note,item.id].map(intakeCell_));
        SpreadsheetApp.flush();seen.add(hash);saved++;
      }
      if(complete&&attachments.length){Gmail.Users.Messages.modify({addLabelIds:[labels.done]},'me',item.id);processed++;}
    }
    const result={saved,duplicates,errors,processed};console.log(JSON.stringify(result));return result;
  }finally{lock.releaseLock();}
}
function runSasayaIntake(){assertOwner_();return intakeProcess_(null);}
function sasayaIntakeTrigger_(e){return intakeProcess_(e);}
function verifySasayaIntake(){
  const actor=assertOwner_(),c=intakeContext_(actor,false),labels=intakeLabels_(false);
  const filters=(Gmail.Users.Settings.Filters.list('me')||{}).filter||[];
  if(!filters.some(f=>f.criteria?.from===c.sender&&f.criteria?.hasAttachment===true&&f.criteria?.query===INTAKE_QUERY_&&(f.action?.addLabelIds||[]).includes(labels.inbox)&&(f.action?.removeLabelIds||[]).includes('SPAM')&&!f.action?.forward))throw new Error('Sender-specific filter missing.');
  if(c.sh.getLastRow()<2)throw new Error('No test attachment registered. Run intake and check label/start date.');
  const rows=c.sh.getRange(2,1,c.sh.getLastRow()-1,INTAKE_HEADERS_.length).getDisplayValues();
  if(!rows.some(r=>r[11]==='OCR_PENDING_REVIEW'&&r[9]))throw new Error('No successful OCR yet. Check the review sheet.');
  const test=intakeClassify_('Bamboo utilities 2027-01');if(test.property!=='BAMBOO'||test.type!=='UTILITIES'||test.hint!=='2027-01')throw new Error('Classification fixture failed.');
  console.log('Filter verified; '+rows.length+' intake attachment record(s). Review OCR against originals before enabling schedule.');
}
function enableSasayaIntake(){
  assertOwner_();verifySasayaIntake();const p=PropertiesService.getScriptProperties(),lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    const existing=ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='sasayaIntakeTrigger_');
    if(existing.length>1)throw new Error('Duplicate triggers. Remove extras manually.');
    const t=existing[0]||ScriptApp.newTrigger('sasayaIntakeTrigger_').timeBased().everyMinutes(15).create();
    p.setProperty('INTAKE_TRIGGER_UID',t.getUniqueId());p.setProperty('INTAKE_ENABLED','TRUE');console.log('Intake scheduled every 15 minutes; review-only.');
  }finally{lock.releaseLock();}
}
function disableSasayaIntake(){
  assertOwner_();const p=PropertiesService.getScriptProperties();p.setProperty('INTAKE_ENABLED','FALSE');
  ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='sasayaIntakeTrigger_').forEach(t=>ScriptApp.deleteTrigger(t));p.deleteProperty('INTAKE_TRIGGER_UID');console.log('Intake schedule disabled.');
}

/** Retry an existing error row in place. No new intake record, no ledger writes. */
function intakeReadText_(doc){
  let last;
  for(let i=0;i<3;i++){
    try{
      const text=DocumentApp.openById(doc.getId()).getBody().getText();
      if(text.trim())return text;
      last=new Error('OCR document text is empty.');
    }catch(e){last=e;}
    if(i<2)Utilities.sleep(1500*(i+1));
  }
  throw last;
}
function retrySasayaIntake(){
  const actor=assertOwner_(),lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    const c=intakeContext_(actor,false);
    const base=intakeFolder_(c.root,'08 Incoming Documents',actor);
    const rows=c.sh.getLastRow()>1?c.sh.getRange(2,1,c.sh.getLastRow()-1,INTAKE_HEADERS_.length).getDisplayValues():[];
    let recovered=0,errors=0,attempted=0;
    for(let i=0;i<rows.length&&attempted<5;i++){
      const r=rows[i];if(r[11]!=='OCR_ERROR_REVIEW')continue;
      attempted++;
      try{
        const hash=r[0];if(!/^[0-9a-f]{64}$/.test(hash)||!['BAMBOO','CHOKO','HIKARI','Unclassified'].includes(r[4]))throw new Error('Invalid review record.');
        const prop=intakeFolder_(base,r[4],actor),originals=intakeFolder_(prop,'Originals - Pending Review',actor),ocr=intakeFolder_(prop,'OCR - Pending Review',actor);
        const original=['.pdf','.jpg','.png','.gif','.bmp'].map(ext=>intakeExistingFile_(originals,hash+ext,actor)).filter(Boolean);
        if(original.length!==1||intakeHash_(original[0].getBlob())!==hash)throw new Error('Original missing or hash mismatch.');
        let doc=intakeExistingFile_(ocr,hash+' OCR',actor);
        if(!doc){const blob=original[0].getBlob();if(blob.getBytes().length>2000000)throw new Error('OCR size limit.');const d=Drive.Files.create({name:hash+' OCR',mimeType:'application/vnd.google-apps.document',parents:[ocr.getId()]},blob,{ocrLanguage:'ja',fields:'id'});doc=intakePrivate_(DriveApp.getFileById(d.id),actor);}
        const json=JSON.stringify(intakeExtract_(intakeReadText_(doc),r[5]));
        if(json.length>40000)throw new Error('Candidate output too large.');
        c.sh.getRange(i+2,10,1,4).setValues([[doc.getUrl(),json,'OCR_PENDING_REVIEW','Retried existing OCR. No ledger changes; verify all fields against original.'].map(intakeCell_)]);
        recovered++;
      }catch(e){errors++;console.warn('Retry row '+(i+2)+': '+String(e.message||e).slice(0,300));}
    }
    SpreadsheetApp.flush();console.log(JSON.stringify({attempted,recovered,errors}));if(errors)throw new Error('OCR retry still has errors. See preceding log.');
  }finally{lock.releaseLock();}
}

/** Prompt for the existing OCR document-read permission from the editor. */
function authorizeSasayaOcr(){
  assertOwner_();
  ScriptApp.requireScopes(ScriptApp.AuthMode.FULL,['https://www.googleapis.com/auth/documents']);
  console.log('Google Docs authorization confirmed.');
}

/** Private portal review, only sanitized candidate fields; no raw OCR text. */
function opsIntakeRows(){
  const actor=assertOwner_(),c=intakeContext_(actor,false);
  const rows=c.sh.getLastRow()>1?c.sh.getRange(2,1,c.sh.getLastRow()-1,INTAKE_HEADERS_.length).getDisplayValues():[];
  return rows.filter(r=>r[5]==='UTILITIES').map(r=>{
    let evidence={};try{evidence=JSON.parse(r[10]||'{}');}catch(_){}
    return {key:r[0],received:r[1],property:r[4],filename:r[7],original:opsOriginal_(r[8]),ocr:opsOriginal_(r[9]),status:r[11],note:r[12],evidence};
  });
}
function intakeBambooPair_(entry){
  if(!entry||entry.confirmed!==true||!/^20\d{2}-(0[1-9]|1[0-2])$/.test(entry.month||''))throw new Error('Verify original and enter supplier month.');
  const start=stage08Date_(entry.start),end=stage08Date_(entry.end);
  if(!start||!end||end.slice(0,7)!==entry.month||start>end||((Date.parse(end)-Date.parse(start))/86400000+1)>62)throw new Error('Invalid service period or supplier month.');
  const integer=(v,min,max)=>{if(typeof v!=='number'||!Number.isSafeInteger(v)||v<min||v>max)throw new Error('Invalid whole-number field.');return v;};
  if(!Array.isArray(entry.meters)||entry.meters.length!==2)throw new Error('Two power notices required.');
  const meters=entry.meters.map((x,i)=>{
    const gross=integer(x.gross,0,100000000),tax=integer(x.tax,0,gross),usage=integer(x.usage,0,100000000),page=integer(x.page,1,100);
    return {type:i?'POWER_LOW':'POWER_GENERAL',gross,tax,usage,page};
  });
  const next=new Date(Date.parse(entry.month+'-01T00:00:00Z'));next.setUTCMonth(next.getUTCMonth()+1);
  return {month:entry.month,cycle:next.toISOString().slice(0,7),start,end,meters};
}
/** Explicit owner approval moves only reviewed supplier evidence into the private
 * review register used by draft billing. It cannot issue or send invoices. */
function opsApproveBambooIntake(key,entry){
  const actor=assertOwner_(),pair=intakeBambooPair_(entry),lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    const c=intakeContext_(actor,false);
    if(!/^[a-f0-9]{64}$/.test(key||''))throw new Error('Invalid record.');
    const rr=c.sh.getRange(2,1,Math.max(1,c.sh.getLastRow()-1),INTAKE_HEADERS_.length).getDisplayValues(),matches=rr.map((r,i)=>({r,i})).filter(x=>x.r[0]===key);
    if(matches.length!==1)throw new Error('Intake record missing or duplicated.');
    const {r,i}=matches[0];
    if(r[4]!=='BAMBOO'||r[5]!=='UTILITIES'||r[11]!=='OCR_PENDING_REVIEW')throw new Error('Only a pending Bamboo utility record can be approved.');
    const base=intakeFolder_(c.root,'08 Incoming Documents',actor),prop=intakeFolder_(base,'BAMBOO',actor),folder=intakeFolder_(prop,'Originals - Pending Review',actor);
    const files=['.pdf','.jpg','.png','.gif','.bmp'].map(ext=>intakeExistingFile_(folder,key+ext,actor)).filter(Boolean);
    if(files.length!==1||intakeHash_(files[0].getBlob())!==key)throw new Error('Original missing or hash mismatch.');
    const db=SpreadsheetApp.openById(c.p.getProperty('REVIEW_DB_ID')),sh=db.getSheetByName('REVIEW_UtilityPDF'),old=stage08Rows_(db,'REVIEW_UtilityPDF');
    const stamp='OWNER_APPROVED_INTAKE',source=files[0].getId();
    const records=pair.meters.map(m=>[pair.month,pair.cycle,'BAMBOO',m.type,pair.start,pair.end,m.usage,'kWh',m.gross,m.tax,files[0].getName(),source,m.page,stamp]);
    const normMonth=v=>v instanceof Date?Utilities.formatDate(v,'Asia/Tokyo','yyyy-MM'):String(v);
    const active=old.filter(v=>v[2]==='BAMBOO'&&pair.meters.some(m=>m.type===v[3])&&!/duplicate|excluded/i.test(String(v[13])));
    const conflict=active.filter(v=>normMonth(v[0])===pair.month||(stage08Date_(v[4])&&stage08Date_(v[5])&&stage08Date_(v[4])<=pair.end&&stage08Date_(v[5])>=pair.start));
    const same=(v,w)=>normMonth(v[0])===w[0]&&normMonth(v[1])===w[1]&&v[2]===w[2]&&v[3]===w[3]&&stage08Date_(v[4])===w[4]&&stage08Date_(v[5])===w[5]&&Number(v[6])===w[6]&&v[7]===w[7]&&Number(v[8])===w[8]&&Number(v[9])===w[9]&&v[11]===source&&Number(v[12])===w[12]&&v[13]===stamp;
    // Recover a prior partial execution only if both rows already match exactly.
    if(conflict.length&&!(conflict.length===2&&records.every(w=>conflict.some(v=>same(v,w)))))throw new Error('An existing supplier month or service period overlaps. No rows added.');
    if(!conflict.length){
      if(sh.getLastRow()+2>1500)throw new Error('Review register capacity reached.');
      const at=sh.getLastRow()+1;sh.getRange(at,1,2,6).setNumberFormat('@');
      sh.getRange(at,1,2,14).setValues(records);SpreadsheetApp.flush();
    }
    c.sh.getRange(i+2,12,1,2).setValues([['OWNER_APPROVED_DRAFT','Verified against original by owner; '+Utilities.formatDate(new Date(),'Asia/Tokyo','yyyy-MM-dd HH:mm:ss')+' JST. Draft billing only.']]);
    SpreadsheetApp.flush();return {ok:true,month:pair.month,cycle:pair.cycle,gross:pair.meters.reduce((n,m)=>n+m.gross,0)};
  }finally{lock.releaseLock();}
}
