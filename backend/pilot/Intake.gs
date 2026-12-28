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

/** Osaka Gas layout-aware candidates; the owner must still compare the original. */
function intakeOsakaCandidates_(normalized){
  const blocks=normalized.split(/(?=請求金額)/).slice(1);
  if(blocks.length!==2||!normalized.includes('大阪ガス'))return null;
  const one=a=>{const u=[...new Set(a)];return u.length===1?u[0]:null;};
  const value=s=>Number(s.replace(/,/g,''));
  const read=s=>{
    const flat=s.replace(/\s/g,'');
    const general=/ベースプラン/.test(flat),low=/動力用プラン/.test(flat);
    const type=general!==low?(general?'POWER_GENERAL':'POWER_LOW'):null;
    const month=one([...flat.matchAll(/(20\d{2})年(0?[1-9]|1[0-2])月分/g)].map(m=>m[1]+'-'+m[2].padStart(2,'0')));
    const periods=[...flat.matchAll(/(20\d{2})年(\d{1,2})月(\d{1,2})日[~〜～-](20\d{2})年(\d{1,2})月(\d{1,2})日\((\d{1,3})日間\)/g)].map(m=>({start:m[1]+'-'+m[2].padStart(2,'0')+'-'+m[3].padStart(2,'0'),end:m[4]+'-'+m[5].padStart(2,'0')+'-'+m[6].padStart(2,'0'),days:Number(m[7])}));
    const period=periods.length===1?periods[0]:null;
    const valid=!!(period&&stage08Date_(period.start)&&stage08Date_(period.end)&&period.end.slice(0,7)===month&&(Date.parse(period.end)-Date.parse(period.start))/86400000+1===period.days&&period.days>0&&period.days<=62);
    const counts=new Map();
    for(const line of s.split(/\r?\n/)){
      const m=line.trim().match(/^([0-9][0-9,]*)\s*円$/);if(!m)continue;
      const n=value(m[1]);if(Number.isSafeInteger(n)&&n>=0)counts.set(n,(counts.get(n)||0)+1);
    }
    // The total is repeated in the notice's gross/total boxes. Require a
    // unique matching printed 10% included-tax token, not a computed tax.
    const labeledGross=one([...flat.matchAll(/請求金額([0-9][0-9,]*)円/g)].map(m=>value(m[1])));
    const labeledTax=one([...flat.matchAll(/内消費税([0-9][0-9,]*)円/g)].map(m=>value(m[1])));
    const candidates=[...counts].filter(([n,count])=>count>=2&&n>0&&[...counts.keys()].some(v=>v!==n&&v===Math.floor(n/11)));
    const gross=labeledGross??(candidates.length===1?candidates[0][0]:null);
    const printedTax=labeledTax??(gross!==null&&counts.has(Math.floor(gross/11))?Math.floor(gross/11):null);
    // Read only the first usage token following the current-usage heading.
    // kWM is a common OCR misreading of kWh; it is still an editable candidate.
    const use=flat.match(/電気ご使用量\([^)]*\)(?:今回メーター指示数\d?前回メーター指示数\d?)?([0-9][0-9,]*)kW(?:h|M)/i);
    return {type,supplierMonth:month,period,valid,gross,printedTax,usageKwh:use?value(use[1]):null};
  };
  const notices=blocks.map(read);
  if(!notices.some(n=>n.type==='POWER_GENERAL')||!notices.some(n=>n.type==='POWER_LOW'))return null;
  const [a,b]=notices;
  const sameMonth=a.supplierMonth&&a.supplierMonth===b.supplierMonth;
  const consistent=sameMonth&&a.period&&b.period&&a.period.start===b.period.start&&a.period.days===b.period.days;
  const valid=notices.filter(n=>n.valid);
  // If a notice's OCR year is wrong, suggest the other valid notice's period
  // only when both starts and printed day counts agree. Never auto-approve.
  const shared=consistent&&valid.length&&valid.every(n=>n.period.end===valid[0].period.end)?valid[0].period:null;
  return {notices:notices.map(n=>({type:n.type,supplierMonth:n.supplierMonth,start:shared?.start??(n.valid?n.period.start:null),end:shared?.end??(n.valid?n.period.end:null),gross:n.gross,printedTax:n.printedTax,usageKwh:n.usageKwh})),periodSuggested:!!shared&&valid.length!==2};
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
  const layout=intakeOsakaCandidates_(normalized);
  return {note:'Unverified OCR candidates only. Compare each notice to original. Layout-derived values are editable suggestions.',notices:layout?.notices??blocks.map(read),periodSuggested:layout?.periodSuggested===true,grossTokens:nums(t,/請求金額([0-9][0-9,]*)円/g),taxTokens:nums(t,/内消費税([0-9][0-9,]*)円/g),repeatedWholeYen,warnings:[...new Set(warnings)]};
}
function intakeCell_(v){return typeof v==='string'&&/^[=+\-@\t\r]/.test(v)?"'"+v:v;}
function intakeHash_(blob){return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,blob.getBytes()).map(x=>('0'+((x+256)%256).toString(16)).slice(-2)).join('');}
function intakeExistingFile_(folder,name,actor){
  const files=folder.getFilesByName(name);if(!files.hasNext())return null;
  const f=intakePrivate_(files.next(),actor);if(files.hasNext())throw new Error('Duplicate stored intake file.');return f;
}

// Structured incoming transfer statement (one month, three-column bank export).
function intakeBankTable_(rows){
 if(!Array.isArray(rows)||rows.length<2||rows.length>101)throw new Error('Bank export must contain 1–100 receipts.');
 const header=rows[0].map(v=>String(v??'').trim());
 if(header.length!==3||!/^\d+$/.test(header[0])||!/^\d+$/.test(header[1])||header[2]!=='当座')throw new Error('Unsupported bank export header.');
 const out=rows.slice(1).map((r,i)=>{
  if(r.length!==3)throw new Error('Bank row width mismatch.');
  const d=String(r[0]??'').trim().match(/^(20\d{2})[./-](\d{1,2})[./-](\d{1,2})$/),date=d?d[1]+'-'+d[2].padStart(2,'0')+'-'+d[3].padStart(2,'0'):'';
  const payer=String(r[1]??'').trim(),raw=String(r[2]??'').trim();
  if(!stage08Date_(date)||!payer||payer.length>100||/[\u0000-\u001f\uFFFD]/.test(payer)||/^[=+\-@]/.test(payer)||!/^(?:\d+|\d{1,3}(?:,\d{3})+)$/.test(raw))throw new Error('Invalid bank receipt field.');
  const amount=Number(raw.replace(/,/g,''));if(!Number.isSafeInteger(amount)||amount<1||amount>100000000)throw new Error('Invalid credit amount.');
  return {date,payer,amount,pairing:'BANK_DIRECT',sourceRow:i+2};
 });
 const months=[...new Set(out.map(r=>r.date.slice(0,7)))];if(months.length!==1)throw new Error('Export one receipt month per file.');
 return {month:months[0],rows:out};
}
function intakeBankCsv_(blob){
 const bytes=blob.getBytes();if(bytes.length>250000)throw new Error('CSV size limit.');
 let t='';try{t=blob.getDataAsString('UTF-8').replace(/^\uFEFF/,'');}catch(_){t='\uFFFD';}
 if(t.includes('\uFFFD')){
  try{t=blob.getDataAsString('Windows-31J');}catch(_){t=blob.getDataAsString('Shift_JIS');}
 }
 if(t.includes('\uFFFD')||t.includes('\u0000'))throw new Error('Unrecognized bank CSV encoding.');
 const rows=Utilities.parseCsv(t).filter(r=>r.some(x=>String(x).trim()!==''));
 return intakeBankTable_(rows);
}
function intakeBankXlsx_(blob){
 if(blob.getBytes().length>250000)throw new Error('Excel size limit.');
 const parts=Utilities.unzip(blob.copyBlob().setContentType('application/zip'));
 if(parts.length>30||parts.reduce((n,p)=>n+p.getBytes().length,0)>2000000)throw new Error('Excel package size limit.');
 if(parts.some(p=>/externalLinks|vbaProject|embeddings|activeX|connections\.xml/i.test(p.getName())))throw new Error('Unsupported linked or executable workbook.');
 const files=new Map();for(const p of parts){if(files.has(p.getName()))throw new Error('Duplicate workbook part.');files.set(p.getName(),p);}
 const xml=path=>{const p=files.get(path);if(!p)throw new Error('Workbook part missing.');const t=p.getDataAsString('UTF-8');if(/<!DOCTYPE|<!ENTITY/i.test(t))throw new Error('Unsafe workbook XML.');return XmlService.parse(t).getRootElement();};
 const book=xml('xl/workbook.xml'),bn=book.getNamespace(),sheets=book.getChild('sheets',bn)?.getChildren('sheet',bn)||[];
 if(sheets.length!==1||[...files.keys()].filter(p=>/^xl\/worksheets\/sheet\d+\.xml$/.test(p)).length!==1)throw new Error('Only a single-sheet bank export is supported.');
 const rels=xml('xl/_rels/workbook.xml.rels'),rn=rels.getNamespace(),sheetId=sheets[0].getAttribute('id',XmlService.getNamespace('http://schemas.openxmlformats.org/officeDocument/2006/relationships'))?.getValue();
 const rel=rels.getChildren('Relationship',rn).filter(e=>e.getAttribute('Id')?.getValue()===sheetId&&e.getAttribute('Type')?.getValue().endsWith('/worksheet')&&!e.getAttribute('TargetMode')&&['worksheets/sheet1.xml','/xl/worksheets/sheet1.xml'].includes(e.getAttribute('Target')?.getValue()));
 if(rel.length!==1)throw new Error('Unsupported Excel sheet mapping.');
 const strings=files.has('xl/sharedStrings.xml')?(()=>{const sr=xml('xl/sharedStrings.xml'),ns=sr.getNamespace();return sr.getChildren('si',ns).map(x=>{const direct=x.getChild('t',ns);return direct?direct.getText():x.getChildren('r',ns).map(y=>y.getChild('t',ns)?.getText()||'').join('');});})():[];
 const root=xml('xl/worksheets/sheet1.xml'),ns=root.getNamespace(),data=root.getChild('sheetData',ns);if(!data)throw new Error('Missing worksheet data.');
 const rows=data.getChildren('row',ns).map((row,i)=>{
  const a=[];if(Number(row.getAttribute('r')?.getValue())!==i+1)throw new Error('Unexpected worksheet row.');
  for(const cell of row.getChildren('c',ns)){
   if(cell.getChild('f',ns))throw new Error('Formula cells are not allowed.');
   const ref=cell.getAttribute('r')?.getValue()||'',m=ref.match(/^([ABC])(\d+)$/),type=cell.getAttribute('t')?.getValue()||'n',v=cell.getChild('v',ns)?.getText()||'';
   if(!m||Number(m[2])!==i+1||a[m[1].charCodeAt(0)-65]!==undefined)throw new Error('Unexpected worksheet column.');
   const n=m[1].charCodeAt(0)-65;
   if(type==='s'){const k=Number(v);if(!/^\d+$/.test(v)||strings[k]===undefined)throw new Error('Invalid shared text.');a[n]=strings[k];}
   else if(type==='n')a[n]=v;
   else if(type==='inlineStr'){a[n]=cell.getChild('is',ns)?.getChild('t',ns)?.getText()||'';}
   else throw new Error('Unsupported bank worksheet cell type.');
  }
  return a;
 });
 return intakeBankTable_(rows);
}
function intakeBankRead_(blob,extension){return extension==='.csv'?intakeBankCsv_(blob):intakeBankXlsx_(blob);}
function intakeAttachmentExt_(a,cls){
 const name=String(a.getName()||'').toLowerCase(),mime=String(a.getContentType()||'').toLowerCase().split(';')[0].trim();
 if(cls.property==='BAMBOO'&&cls.type==='PAYMENTS'){
  if(name.endsWith('.csv')&&['text/csv','application/csv','text/plain','application/vnd.ms-excel','application/octet-stream'].includes(mime))return '.csv';
  if(name.endsWith('.xlsx')&&['application/vnd.openxmlformats-officedocument.spreadsheetml.sheet','application/octet-stream'].includes(mime))return '.xlsx';
 }
 return {'application/pdf':'.pdf','image/jpeg':'.jpg','image/png':'.png','image/gif':'.gif','image/bmp':'.bmp'}[mime]||null;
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
        const extension=intakeAttachmentExt_(a,cls);if(!extension){complete=false;errors++;continue;}
        if(a.getBytes().length>10000000){complete=false;errors++;continue;}
        const hash=intakeHash_(a);if(seen.has(hash)){duplicates++;continue;}
        const propFolder=intakeFolder_(base,cls.property,actor), originalFolder=intakeFolder_(propFolder,'Originals - Pending Review',actor), ocrFolder=intakeFolder_(propFolder,'OCR - Pending Review',actor);

        const originalName=hash+extension, docName=hash+' OCR';
        let original=intakeExistingFile_(originalFolder,originalName,actor);
        if(!original)original=intakePrivate_(originalFolder.createFile(a.copyBlob().setName(originalName)),actor);
        if(intakeHash_(original.getBlob())!==hash)throw new Error('Stored original hash mismatch.');
        let doc=null,result={},status='OCR_PENDING_REVIEW',note='No ledger changes. Verify original and all extracted fields.';
        const bank=['.csv','.xlsx'].includes(extension);
        try{
          if(bank){result=intakeBankRead_(original.getBlob(),extension);if(cls.hint&&cls.hint!==result.month)throw new Error('Subject month and bank month differ.');status='BANK_PENDING_REVIEW';note='Direct bank data. Verify source and invoice assignments; no ledger changes.';}
          else{
          if(a.getBytes().length>2000000)throw new Error('OCR size limit.');
          doc=intakeExistingFile_(ocrFolder,docName,actor);
          if(!doc){const d=Drive.Files.create({name:docName,mimeType:'application/vnd.google-apps.document',parents:[ocrFolder.getId()]},a.copyBlob(),{ocrLanguage:'ja',fields:'id'});doc=intakePrivate_(DriveApp.getFileById(d.id),actor);}
          const body=intakeReadText_(doc);
          result=intakeExtract_(body,cls.type);}
        }catch(e){status=bank?'BANK_ERROR_REVIEW':'OCR_ERROR_REVIEW';note=bank?'Bank file rejected. Check format and month; re-export a corrected file.':'OCR read/extraction failed. Original retained; retry permitted.';console.warn(bank?'Bank file format validation failed.':('OCR read/extraction: '+String(e.message||e).slice(0,300)));errors++;}
        const json=JSON.stringify(result);if(json.length>40000){status=bank?'BANK_ERROR_REVIEW':'OCR_ERROR_REVIEW';note='Candidate output too large. Review the OCR document directly.';}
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
  if(!rows.some(r=>['OCR_PENDING_REVIEW','OWNER_APPROVED_DRAFT'].includes(r[11])&&r[9]))throw new Error('No successful OCR yet. Check the review sheet.');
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
    // Re-extract existing pending records from the same private OCR document;
    // do not re-upload or modify its saved original or approval state.
    if(r[11]==='OCR_PENDING_REVIEW'&&r[4]==='BAMBOO'&&r[9])try{
      const base=intakeFolder_(c.root,'08 Incoming Documents',actor),prop=intakeFolder_(base,'BAMBOO',actor),folder=intakeFolder_(prop,'OCR - Pending Review',actor);
      const doc=intakeExistingFile_(folder,r[0]+' OCR',actor);if(doc)evidence=intakeExtract_(intakeReadText_(doc),r[5]);
    }catch(_){/* Retain stored candidates if OCR reread fails. */}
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


/** Handwritten payment OCR: preserve uncertain or unpaired fields for owner review. */
function intakePayKana_(v){return String(v||'').normalize('NFKC').replace(/[\u3041-\u3096]/g,s=>String.fromCharCode(s.charCodeAt(0)+96)).replace(/[ァィゥェォッャュョヮ]/g,c=>({'ァ':'ア','ィ':'イ','ゥ':'ウ','ェ':'エ','ォ':'オ','ッ':'ツ','ャ':'ヤ','ュ':'ユ','ョ':'ヨ','ヮ':'ワ'})[c]).replace(/[\s・･、,]/g,'');}
function intakePayMonth_(subject){const dates=[...String(subject||'').normalize('NFKC').matchAll(/\b(20\d{2})\s*[-/.]\s*(0?[1-9]|1[0-2])\b/g)].map(m=>m[1]+'-'+m[2].padStart(2,'0'));return new Set(dates).size===1?dates[0]:'';}
function intakePayParse_(text,hint){
 const rows=[],pending=[],amounts=[];let lastDay=0,month=hint;
 const push=()=>{if(pending.length&&amounts.length===pending.length)pending.forEach((r,j)=>{r.amount=amounts[j];r.pairing=pending.length===1?'SINGLE':'READING_ORDER';});rows.push(...pending);pending.length=0;amounts.length=0;};
 const amt=s=>{const v=Number(s.replace(/[,()円\s]/g,''));return Number.isSafeInteger(v)&&v>0&&v<=100000000?v:null;};
 for(const original of String(text||'').normalize('NFKC').split(/\r?\n/)){
  const line=original.trim();if(!line)continue;
  const d=line.match(/^(?:(\d{1,2})\/)?(\d{1,2})\s*([ァ-ヿー].*)$/);
  if(d){
   if(amounts.length)push();
   if(d[1]&&month&&Number(d[1])!==Number(month.slice(5)))month='';
   const day=Number(d[2]),candidate=month?month+'-'+String(day).padStart(2,'0'):'';
   const date=day>=lastDay&&stage08Date_(candidate)?candidate:'';
   if(date)lastDay=day;
   pending.push({date,payer:'',amount:null,pairing:'UNPAIRED',raw:line}); 
  }
  let rest=d?d[3]:line;
  if(/^[(]?\d[\d,]*[)]?\s*円?$/.test(rest)){amounts.push(amt(rest));continue;}
  const m=rest.match(/\s+([(]?\d[\d,]*[)]?\s*円?)$/);
  if(m){amounts.push(amt(m[1]));rest=rest.slice(0,m.index).trim();}
  rest=rest.replace(/\([^)]*\)/g,'').trim();
  if(!rest)continue;
  if(!/^[ァ-ヿー\s・]+$/.test(rest))continue;
  let r=pending[pending.length-1];
  if(!d&&amounts.length){push();r=null;}
  if(!r||(!d&&r.payer.trim().split(/\s+/).length>=2)){r={date:'',payer:'',amount:null,pairing:'UNPAIRED',raw:line};pending.push(r);}
  r.payer=(r.payer+' '+rest).trim();
 }
 push();
 return rows.filter(r=>r.payer||r.amount!==null).slice(0,100);
}
function intakePayAliases_(db){
 const sh=db.getSheetByName('REVIEW_Bamboo'),head=sh.getRange(1,1,1,28).getDisplayValues()[0];
 if(head[1]!=='Room'||head[13]!=='Kana 1'||head[14]!=='Kana 2'||!head[23].startsWith('Bank remitter kana 1')||!head[24].startsWith('Bank remitter kana 2'))throw new Error('Payer alias schema mismatch.');
 const out=[];
 for(const r of sh.getRange(2,1,Math.max(1,sh.getLastRow()-1),28).getDisplayValues()){
  if(r[20]!=='CURRENT_SNAPSHOT'||!Number(r[2])||!stage08Room_(r[1]))continue;
  const a=r[13].trim().split(/\s+/),b=r[14].trim().split(/\s+/),shared=a.length===2&&b.length===2&&a[0]===b[0]?a.join(' ')+' '+b[1]:'';
  const names=[r[13],r[14],r[23],r[24],r[13]&&r[14]?r[13]+' '+r[14]:'',shared].filter(Boolean);
  for(const name of names)out.push({room:r[1],name,kana:intakePayKana_(name)});
 }
 return out;
}
function intakePaySignature_(r){return [r.date,intakePayKana_(r.payer),r.amount].join('|');}
function intakePayPrior_(r,prior){
 const exact=prior.filter(p=>intakePaySignature_(p)===intakePaySignature_(r));
 if(exact.length)return {kind:exact.length===1?'EXACT':'AMBIGUOUS',receipt:exact.length===1?exact[0]:null};
 const kana=intakePayKana_(r.payer);
 const nearby=prior.filter(p=>p.date.slice(0,7)===String(r.date||'').slice(0,7)&&((kana&&intakePayKana_(p.payer)===kana)||(r.room&&String(p.room)===String(r.room))||(p.date===r.date&&p.amount===r.amount)));
 return {kind:nearby.length?'POSSIBLE':'NEW',receipt:null};
}
function intakePayMatch_(payer,aliases){const k=intakePayKana_(payer);const rooms=[...new Set(aliases.filter(a=>k&&a.kana===k).map(a=>a.room))];return rooms.length===1?rooms[0]:'';}
const INTAKE_PAY_HEADERS_=['source_hash','approved_at_jst','property','report_month','verified_receipts_json'];
function intakePayBook_(db,create){
 let sh=db.getSheetByName('REVIEW_PaymentIntake');
 if(!sh&&create){sh=db.insertSheet('REVIEW_PaymentIntake');sh.getRange(1,1,1,INTAKE_PAY_HEADERS_.length).setValues([INTAKE_PAY_HEADERS_]);sh.setFrozenRows(1);}
 if(!sh)return null;
 if(sh.getLastRow()<1||sh.getLastRow()>1500||JSON.stringify(sh.getRange(1,1,1,INTAKE_PAY_HEADERS_.length).getDisplayValues()[0])!==JSON.stringify(INTAKE_PAY_HEADERS_))throw new Error('Payment review schema mismatch.');
 return sh;
}
function intakePaySaved_(db){
 const sh=intakePayBook_(db,false);return !sh||sh.getLastRow()<2?[]:sh.getRange(2,1,sh.getLastRow()-1,5).getDisplayValues().map(r=>({key:r[0],approved:r[1],property:r[2],month:r[3],receipts:JSON.parse(r[4])}));
}
function opsPaymentIntakeRows(){
 const actor=assertOwner_(),c=intakeContext_(actor,false),db=SpreadsheetApp.openById(c.p.getProperty('REVIEW_DB_ID')),aliases=intakePayAliases_(db),saved=intakePaySaved_(db);
 const invoices=opsReviewData().invoices.filter(x=>x.property==='BAMBOO'&&x.classification==='EXTERNAL'&&Number.isSafeInteger(x.gross)).map(x=>({key:x.testKey,room:x.account,cycle:x.cycle,gross:x.gross,date:x.date}));
 const records=c.sh.getLastRow()>1?c.sh.getRange(2,1,c.sh.getLastRow()-1,INTAKE_HEADERS_.length).getDisplayValues():[];
 const pending=records.filter(r=>r[4]==='BAMBOO'&&r[5]==='PAYMENTS'&&!saved.some(s=>s.key===r[0])).map(r=>{
  const month=intakePayMonth_(r[3])||r[6],data={key:r[0],filename:r[7],received:r[1],month,original:opsOriginal_(r[8]),ocr:opsOriginal_(r[9]),status:r[11],rows:[]};
  if(r[11]==='BANK_PENDING_REVIEW'){
   const result=JSON.parse(r[10]||'{}');data.month=result.month;data.direct=true;data.rows=result.rows.map(x=>({...x,room:intakePayMatch_(x.payer,aliases)}));
  }else if(r[11]==='OCR_PENDING_REVIEW'&&r[9]){
   const base=intakeFolder_(c.root,'08 Incoming Documents',actor),prop=intakeFolder_(base,'BAMBOO',actor),folder=intakeFolder_(prop,'OCR - Pending Review',actor),doc=intakeExistingFile_(folder,r[0]+' OCR',actor);
   if(doc)data.rows=intakePayParse_(intakeReadText_(doc),month).map(x=>({...x,room:intakePayMatch_(x.payer,aliases)}));
  }
  return data;
 });
 return {pending,saved:saved.map(s=>({...s,original:opsOriginal_(records.find(r=>r[0]===s.key)?.[8])})),invoices,rooms:[...new Set(aliases.map(a=>a.room))],aliases:aliases.map(a=>({room:a.room,kana:a.kana}))};
}
/** Owner-approved remittance evidence, not a bank import or live ledger posting. */
function opsApprovePaymentIntake(key,entry){
 const actor=assertOwner_(),lock=LockService.getScriptLock();lock.waitLock(30000);
 try{
  if(!/^[a-f0-9]{64}$/.test(key||'')||entry?.confirmed!==true||!/^20\d{2}-(0[1-9]|1[0-2])$/.test(entry.month||'')||!Array.isArray(entry.rows)||entry.rows.length<1||entry.rows.length>100)throw new Error('Complete and verify the report.');
  const c=intakeContext_(actor,false),db=SpreadsheetApp.openById(c.p.getProperty('REVIEW_DB_ID')),saved=intakePaySaved_(db);
  if(saved.some(x=>x.key===key))throw new Error('Report already approved.');
  const matches=c.sh.getRange(2,1,Math.max(1,c.sh.getLastRow()-1),INTAKE_HEADERS_.length).getDisplayValues().filter(r=>r[0]===key&&r[4]==='BAMBOO'&&r[5]==='PAYMENTS'&&['OCR_PENDING_REVIEW','BANK_PENDING_REVIEW'].includes(r[11]));
  if(matches.length!==1)throw new Error('Pending source missing or ambiguous.');
  const base=intakeFolder_(c.root,'08 Incoming Documents',actor),prop=intakeFolder_(base,'BAMBOO',actor),folder=intakeFolder_(prop,'Originals - Pending Review',actor);
  const files=['.pdf','.jpg','.png','.gif','.bmp','.csv','.xlsx'].map(ext=>intakeExistingFile_(folder,key+ext,actor)).filter(Boolean);
  if(files.length!==1||intakeHash_(files[0].getBlob())!==key)throw new Error('Original missing or hash mismatch.');
  if(matches[0][11]==='BANK_PENDING_REVIEW'){
   const ext=files[0].getName().endsWith('.csv')?'.csv':files[0].getName().endsWith('.xlsx')?'.xlsx':null;
   if(!ext)throw new Error('Structured original format mismatch.');
   const bank=intakeBankRead_(files[0].getBlob(),ext);
   if(bank.month!==entry.month||entry.rows.length!==bank.rows.length||bank.rows.some((r,i)=>r.date!==entry.rows[i].date||r.payer!==String(entry.rows[i].payer||'').trim()||r.amount!==entry.rows[i].amount))throw new Error('Bank receipt fields changed or rows omitted. Verify against original.');
  }
  const invoices=opsReviewData().invoices.filter(x=>x.property==='BAMBOO'&&x.classification==='EXTERNAL'&&Number.isSafeInteger(x.gross));
  const prior=saved.flatMap(x=>x.receipts),seen=new Set(),matchedPrior=new Set(),rows=[];let skipped=0;
  for(const r of entry.rows){
   const date=stage08Date_(r.date),payer=String(r.payer||'').trim(),amount=r.amount,invoice=invoices.filter(x=>x.testKey===r.invoiceKey&&x.account===String(r.room)&&date&&x.date&&x.date<=date);
   if(!date||date.slice(0,7)!==entry.month||!payer||payer.length>100||!Number.isSafeInteger(amount)||amount<1||amount>100000000||invoice.length!==1)throw new Error('Invalid receipt or invoice selection. Verify each row and the receipt month.');
   const x=invoice[0],row={date,payer,amount,room:x.account,invoiceKey:x.testKey,cycle:x.cycle,gross:x.gross};
   const sig=intakePaySignature_(row);
   if(seen.has(sig))throw new Error('Repeated receipt within this report. Verify the source before approval.');
   seen.add(sig);
   const match=intakePayPrior_(row,prior);
   if(match.kind==='AMBIGUOUS')throw new Error('Ambiguous previously approved receipt. Owner review required.');
   if(match.kind==='EXACT'){
    if(match.receipt.room!==row.room||match.receipt.invoiceKey!==row.invoiceKey)throw new Error('An already approved receipt has a different invoice or room. Do not reassign it here.');
    if(matchedPrior.has(match.receipt))throw new Error('Same prior receipt referenced twice.');matchedPrior.add(match.receipt);skipped++;continue;
   }
   if(r.sameReceiptConfirmed===true){
    const possible=prior.filter(p=>p.date===row.date&&p.amount===row.amount&&p.room===row.room&&p.invoiceKey===row.invoiceKey);
    if(match.kind!=='POSSIBLE'||possible.length!==1||r.distinctConfirmed===true)throw new Error('Cannot identify a unique previously approved receipt to exclude.');
    if(matchedPrior.has(possible[0]))throw new Error('Same prior receipt referenced twice.');matchedPrior.add(possible[0]);skipped++;continue;
   }
   if(match.kind==='POSSIBLE'&&r.distinctConfirmed!==true)throw new Error('A similar receipt was previously approved. Confirm that this is a separate receipt.');
   rows.push(row);
  }
  const json=JSON.stringify(rows);if(json.length>40000)throw new Error('Report too large.');
  const sh=intakePayBook_(db,true),row=sh.getLastRow()+1;if(row>1500)throw new Error('Payment review register capacity reached.');sh.getRange(row,1,1,5).setNumberFormat('@').setValues([[key,Utilities.formatDate(new Date(),'Asia/Tokyo','yyyy-MM-dd HH:mm:ss'),'BAMBOO',entry.month,json].map(intakeCell_)]);SpreadsheetApp.flush();
  return {ok:true,count:rows.length,skipped,total:rows.reduce((n,r)=>n+r.amount,0)};
 }finally{lock.releaseLock();}
}
