/** Baruch backend foundation. Deploy as a web app from SCM UI's owned account. */
const BARUCH_UNITS = ['Transport Unit','Academic Unit','Bible Study Unit','Hallelujah Choir','Deliverance Theatre Group','Library Unit','Newbreed House','Publication and Publicity Unit','Prayer Unit','Technical Unit','Ushering Unit','Evangelism Unit','School Visitation and Child Evangelism Unit','Counselling and Follow-up unit'];
const BARUCH_SHEETS = { settings:'Settings', contacts:'Contacts', requests:'Report Requests', submissions:'Submissions', committees:'Committees', links:'Report Links', log:'Notification Log', cycles:'Weekly Cycles' };
const BARUCH_CONFIG = {
  timezone: 'Africa/Lagos',
  weeklyDeadlineDay: 'TUESDAY', weeklyDeadlineTime: '23:59',
  weeklyReminderDays: ['THURSDAY','MONDAY'], weeklyReminderTime: '21:00',
  cycleStartDay: 'WEDNESDAY', cycleNoticeHour: 9
};
/** A weekly reporting cycle runs Wednesday 00:00 to Tuesday 23:59 (Africa/Lagos). */
const BARUCH_CYCLE_BACK = { WEDNESDAY:0, THURSDAY:1, FRIDAY:2, SATURDAY:3, SUNDAY:4, MONDAY:5, TUESDAY:6 };
function cycleStart_(date,tz) {
  const day=Utilities.formatDate(date,tz,'EEEE').toUpperCase();
  return new Date(date.getTime()-(BARUCH_CYCLE_BACK[day]||0)*86400000);
}
function cycleId_(date,tz) { return Utilities.formatDate(cycleStart_(date,tz),tz,"YYYY-'W'ww"); }
function cycleDeadline_(start,tz) { return Utilities.formatDate(new Date(start.getTime()+6*86400000),tz,'yyyy-MM-dd')+' 23:59'; }
function ensureWeeklyCycle_(ss,now) {
  const tz=BARUCH_CONFIG.timezone, week=cycleId_(now,tz);
  const sh=ensureSheet_(BARUCH_SHEETS.cycles,['Week ID','Cycle start','Deadline','Cycle notice sent','Notice sent at','Status']);
  const found=findRow_(sh,1,week);
  if(found) return {row:found.row,week:week};
  const start=cycleStart_(now,tz);
  sh.appendRow([week,Utilities.formatDate(start,tz,'yyyy-MM-dd'),cycleDeadline_(start,tz),'FALSE','','Open']);
  return {row:sh.getLastRow(),week:week};
}
function weeklyCompliance_(ss,now) {
  const tz=BARUCH_CONFIG.timezone, cycle=ensureWeeklyCycle_(ss,now);
  const sh=ss.getSheetByName(BARUCH_SHEETS.cycles);
  const deadline=String(sh.getRange(cycle.row,3).getValue()||'');
  const noticeSent=String(sh.getRange(cycle.row,4).getValue()).toLowerCase()==='true';
  const submitted=new Set();
  rows_(BARUCH_SHEETS.submissions).forEach(x=>{
    if(String(x.values[1]||'')===cycle.week && String(x.values[7]||'').toLowerCase()==='submitted') submitted.add(String(x.values[3]||'').trim().toLowerCase());
  });
  const contacts=rows_(BARUCH_SHEETS.contacts);
  const unitStatuses=BARUCH_UNITS.map(unit=>{
    const done=submitted.has(unit.toLowerCase());
    const active=contacts.filter(x=>String(x.values[0]||'').trim().toLowerCase()===unit.toLowerCase() && String(x.values[4]).toLowerCase()==='true');
    return {unit:unit,submitted:done,recipients:active.map(x=>String(x.values[2]||'').trim()).filter(Boolean),name:active[0]?active[0].values[1]:''};
  });
  const outstanding=unitStatuses.filter(x=>!x.submitted).map(x=>x.unit);
  let pastDeadline=false;
  try { pastDeadline=now.getTime()>Utilities.parseDate(deadline,BARUCH_CONFIG.timezone,'yyyy-MM-dd HH:mm').getTime(); } catch(e) {}
  return {week:cycle.week,cycleStart:String(sh.getRange(cycle.row,2).getValue()||''),deadline:deadline,noticeSent:noticeSent,
    expected:BARUCH_UNITS.length,submittedCount:BARUCH_UNITS.length-outstanding.length,outstandingCount:outstanding.length,
    overdueCount:pastDeadline?outstanding.length:0,overdue:pastDeadline?outstanding:[],unitStatuses:unitStatuses};
}

function doGet(e) {
  const action = e && e.parameter && e.parameter.action;
  if (action === 'health') return json_({ok:true,service:'Baruch'});
  if (action === 'config') return json_({ok:true,clientId:PropertiesService.getScriptProperties().getProperty('BARUCH_GOOGLE_CLIENT_ID') || ''});
  return json_({ok:false,error:'Use the authenticated API.'});
}
function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents || '{}');
    const identity = verifyIdentity_(payload.idToken);
    if (!identity.ok) throw new Error('Sign in with an approved Google account to continue.');
    if(payload.action==='verifyAdmin') { if(!isAdmin_(identity.email)) throw new Error('This Google account is not on the SCM UI admin list.'); return json_({ok:true,result:{email:identity.email}}); }
    const adminOnly = ['adminData','setupWorkspace','connectWeeklyForm','createRequest','updateRequest','deleteRequest','saveContacts','saveCommittee','deleteCommittee','saveReportLink','deleteReportLink','saveSettings','sendReminder','saveAdminNote'];
    if (adminOnly.includes(payload.action) && !isAdmin_(identity.email)) throw new Error('This action is reserved for SCM UI administrators.');
    let result;
    switch (payload.action) {
      case 'myReports': result = myReports_(identity.email); break;
      case 'submitReport': result = submitReport_(payload); break;
      case 'adminData': result = adminData_(); break;
      case 'setupWorkspace': result = setupWorkspace_(); break;
      case 'connectWeeklyForm': result = connectWeeklyForm_(payload.formId || payload.formUrl || ''); break;
      case 'createRequest': result = createRequest_(payload, identity.email); break;
      case 'updateRequest': result = updateRequest_(payload); break;
      case 'deleteRequest': result = deleteRowById_(BARUCH_SHEETS.requests, 1, payload.id); break;
      case 'saveContacts': result = saveContacts_(payload.contacts || []); break;
      case 'saveCommittee': result = saveCommittee_(payload.committee || {}); break;
      case 'deleteCommittee': result = deleteRowById_(BARUCH_SHEETS.committees, 1, payload.id); break;
      case 'saveReportLink': result = saveReportLink_(payload.link || {}); break;
      case 'deleteReportLink': result = deleteRowById_(BARUCH_SHEETS.links, 1, payload.id); break;
      case 'saveSettings': result = saveSettings_(payload.settings || {}); break;
      case 'sendReminder': result = sendRequestReminder_(payload.id); break;
      case 'saveAdminNote': result = saveAdminNote_(payload.id, payload.note || ''); break;
      default: throw new Error('Unknown action');
    }
    if(payload.action==='adminData' && result) result.adminEmail=identity.email;
    return json_({ok:true,email:identity.email,result:result});
  } catch (err) { return json_({ok:false,error:String(err)}); }
}
function verifyIdentity_(token) {
  if (!token) return {ok:false};
  const response = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(token), {muteHttpExceptions:true});
  if (response.getResponseCode() !== 200) return {ok:false};
  const info = JSON.parse(response.getContentText());
  const expected = PropertiesService.getScriptProperties().getProperty('BARUCH_GOOGLE_CLIENT_ID');
  if (!info.email || info.email_verified !== 'true' || !expected || info.aud !== expected) return {ok:false};
  return {ok:true,email:String(info.email).toLowerCase()};
}
function isAdmin_(email) {
  return (PropertiesService.getScriptProperties().getProperty('BARUCH_ADMIN_EMAILS') || '').split(/[\s,;]+/).map(x=>x.trim().toLowerCase()).includes(email);
}
function spreadsheet_() {
  const id=PropertiesService.getScriptProperties().getProperty('BARUCH_SPREADSHEET_ID');
  if(!id) throw new Error('SCM UI spreadsheet is not configured in Apps Script properties.');
  return SpreadsheetApp.openById(id);
}
function ensureSheet_(name, headers) {
  const ss=spreadsheet_(); let sh=ss.getSheetByName(name); if(!sh) sh=ss.insertSheet(name);
  if(sh.getLastRow()===0) { sh.appendRow(headers); return sh; }
  const old=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0];
  if(old.join('|')===headers.join('|')) return sh;
  const values=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).getValues():[];
  if(name===BARUCH_SHEETS.committees && old[0]==='Committee') {
    sh.clearContents(); sh.appendRow(headers);
    values.forEach(r=>sh.appendRow([Utilities.getUuid(),r[0],r[1],r[2],r[3],r[4],r[5],r[6],r[7]]));
  } else if(name===BARUCH_SHEETS.links && old[0]==='Timestamp') {
    sh.clearContents(); sh.appendRow(headers);
    values.forEach(r=>sh.appendRow([Utilities.getUuid(),r[1],r[2],r[3],r[4],r[0]]));
  } else {
    sh.getRange(1,1,1,headers.length).setValues([headers]);
    if(headers.length>old.length) sh.getRange(1,old.length+1,1,headers.length-old.length).setValues([headers.slice(old.length)]);
  }
  return sh;
}
function rows_(sheetName) {
  const sh=spreadsheet_().getSheetByName(sheetName); if(!sh || sh.getLastRow()<2) return [];
  return sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).getValues().map((r,i)=>({row:i+2,values:r}));
}
function adminData_() {
  const ss=spreadsheet_();
  return {requests:rows_(BARUCH_SHEETS.requests).map(x=>({id:String(x.values[0]),type:x.values[1],unit:x.values[2],link:x.values[3],deadline:x.values[4],reminders:x.values[5],status:x.values[6],note:x.values[7]||'',email:x.values[10]||'',row:x.row})),
    submissions:rows_(BARUCH_SHEETS.submissions).map(x=>({timestamp:x.values[0],requestId:x.values[1],type:x.values[2],unit:x.values[3],name:x.values[4],email:x.values[5],link:x.values[6],status:x.values[7]})),
    contacts:rows_(BARUCH_SHEETS.contacts).map(x=>({unit:x.values[0],name:x.values[1],email:x.values[2],phone:x.values[3],active:String(x.values[4]).toLowerCase()==='true'})),
    committees:rows_(BARUCH_SHEETS.committees).map(x=>({id:String(x.values[0]),name:x.values[1],head:x.values[2],email:x.values[3],programme:x.values[4],frequency:x.values[5],start:x.values[6],end:x.values[7],status:x.values[8]})),
    links:rows_(BARUCH_SHEETS.links).map(x=>({id:String(x.values[0]),unit:x.values[1],type:x.values[2],url:x.values[3],owner:x.values[4],created:x.values[5]})),
    settings:settingsObject_(),units:BARUCH_UNITS,
    cycles:rows_(BARUCH_SHEETS.cycles).map(x=>({week:String(x.values[0]),start:x.values[1],deadline:x.values[2],noticeSent:String(x.values[3]).toLowerCase()==='true',status:x.values[5]})),
    compliance:weeklyCompliance_(spreadsheet_(),new Date())};
}
function settingsObject_() {
  const sh=spreadsheet_().getSheetByName(BARUCH_SHEETS.settings), out={};
  if(sh && sh.getLastRow()>1) sh.getRange(2,1,sh.getLastRow()-1,2).getValues().forEach(r=>out[String(r[0])]=r[1]);
  return out;
}
function createRequest_(p, actor) {
  if(!p.unit || !p.type) throw new Error('Report type and unit or committee are required.');
  const sh=ensureSheet_(BARUCH_SHEETS.requests,['Request ID','Type','Unit / Committee','Report link','Deadline','Reminder schedule','Status','Admin note','Created by','Created at','Recipient email']);
  const id=Utilities.getUuid();
  sh.appendRow([id,p.type,p.unit,p.link||'',p.deadline||'',JSON.stringify(p.reminders||[]),'Open',p.note||'',actor,new Date(),p.email||'']);
  if(p.email) sendMail_(p.email,`SCM UI ${p.type} request — ${p.unit}`,`Hello ${p.name||''},\n\nSCM UI is requesting a ${p.type.toLowerCase()} for ${p.unit}.${p.deadline?' Please submit by '+p.deadline+'.':''}${p.link?'\n\nReport link: '+p.link:''}\n\nSCM UI Administration`);
  return {id:id};
}
function updateRequest_(p) {
  const sh=spreadsheet_().getSheetByName(BARUCH_SHEETS.requests); if(!sh) throw new Error('Requests sheet is missing.');
  const found=findRow_(sh,1,p.id); if(!found) throw new Error('Request not found.');
  const row=found.row, old=sh.getRange(row,1,1,sh.getLastColumn()).getValues()[0];
  sh.getRange(row,2,1,7).setValues([[p.type||old[1],p.unit||old[2],p.link||'',p.deadline||'',JSON.stringify(p.reminders||[]),p.status||old[6],p.note||old[7]||'']]);
  if(p.email!==undefined) sh.getRange(row,11).setValue(p.email);
  return {id:p.id};
}
function deleteRowById_(sheetName,col,id) { const sh=spreadsheet_().getSheetByName(sheetName); if(!sh) return false; const f=findRow_(sh,col,id); if(f) sh.deleteRow(f.row); return !!f; }
function findRow_(sh,col,id) { if(!sh||sh.getLastRow()<2) return null; const vals=sh.getRange(2,col,sh.getLastRow()-1,1).getDisplayValues(); for(let i=0;i<vals.length;i++) if(vals[i][0]===String(id)) return {row:i+2}; return null; }
function saveContacts_(contacts) {
  const sh=ensureSheet_(BARUCH_SHEETS.contacts,['Unit','Name','Email','Phone','Active']);
  if(!Array.isArray(contacts)||!contacts.length) throw new Error('Add at least one contact.');
  contacts.forEach(c=>{
    const email=String(c.email||'').trim().toLowerCase();
    const unit=String(c.unit||'').trim();
    if(!unit||!email||!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('Every contact needs a unit/office and valid email.');
    const vals=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,5).getValues():[];
    const idx=vals.findIndex(r=>String(r[0]||'').trim().toLowerCase()===unit.toLowerCase() && String(r[2]||'').trim().toLowerCase()===email);
    const row=[unit,String(c.name||'').trim(),email,String(c.phone||'').trim(),c.active!==false];
    if(idx>=0) sh.getRange(idx+2,1,1,5).setValues([row]); else sh.appendRow(row);
  });
  return {saved:contacts.length};
}
function saveCommittee_(c) { const sh=ensureSheet_(BARUCH_SHEETS.committees,['ID','Committee','Head name','Head email','Programme','Frequency','Start date','End date','Status']); if(!c.name) throw new Error('Committee name is required.'); const id=c.id||Utilities.getUuid(); const f=findRow_(sh,1,id); const row=[id,c.name,c.head||'',c.email||'',c.programme||'',c.frequency||'',c.start||'',c.end||'',c.status||'Active']; if(f) sh.getRange(f.row,1,1,row.length).setValues([row]); else sh.appendRow(row); if(c.email && c.link) sendMail_(c.email,`SCM UI committee report link — ${c.name}`,`Hello ${c.head||''},\n\n${c.programme||'Your committee'} report link: ${c.link}\n${c.deadline?'Deadline: '+c.deadline:''}`); return {id:id}; }
function saveReportLink_(l) { const sh=ensureSheet_(BARUCH_SHEETS.links,['ID','Unit / Committee','Report type','Link','Owner email','Created']); if(!l.unit||!l.url) throw new Error('A unit or committee and report URL are required.'); const id=l.id||Utilities.getUuid(); const f=findRow_(sh,1,id); const row=[id,l.unit,l.type||'Report link',l.url,l.email||'',l.created||new Date()]; if(f) sh.getRange(f.row,1,1,row.length).setValues([row]); else sh.appendRow(row); return {id:id}; }
function saveSettings_(settings) { const sh=ensureSheet_(BARUCH_SHEETS.settings,['Key','Value']); Object.keys(settings).forEach(key=>{const vals=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,2).getValues():[];const idx=vals.findIndex(r=>String(r[0])===key);if(idx>=0) sh.getRange(idx+2,2).setValue(settings[key]);else sh.appendRow([key,settings[key]]);}); return settingsObject_(); }
function sendMail_(to,subject,body) { MailApp.sendEmail({to:to,subject:subject,body:body,name:'SCM UI Baruch Reports'}); }
function sendRequestReminder_(id) { const sh=spreadsheet_().getSheetByName(BARUCH_SHEETS.requests), f=sh&&findRow_(sh,1,id); if(!f) throw new Error('Request not found.'); const r=sh.getRange(f.row,1,1,sh.getLastColumn()).getValues()[0], unit=r[2]; const contacts=rows_(BARUCH_SHEETS.contacts).filter(x=>x.values[0]===unit&&String(x.values[4]).toLowerCase()==='true'); if(!contacts.length) throw new Error('No active contact email is listed for '+unit+'.'); contacts.forEach(c=>sendMail_(c.values[2],`Reminder: SCM UI ${r[1]} — ${unit}`,`A reminder to submit the ${r[1].toLowerCase()} for ${unit}.${r[4]?' Deadline: '+r[4]+'.':''}${r[3]?'\n\nReport link: '+r[3]:''}`)); return {sent:contacts.length}; }
function saveAdminNote_(id,note) { const sh=spreadsheet_().getSheetByName(BARUCH_SHEETS.requests), f=sh&&findRow_(sh,1,id); if(!f) throw new Error('Request not found.'); sh.getRange(f.row,8).setValue(note); return true; }
function myReports_(email) {
  const admin=isAdmin_(email);
  const contacts=rows_(BARUCH_SHEETS.contacts).filter(x=>String(x.values[2]||'').trim().toLowerCase()===email && String(x.values[4]).toLowerCase()==='true');
  const units=[...new Set(contacts.map(x=>String(x.values[0]||'').trim()).filter(Boolean))];
  const committeeMember=rows_(BARUCH_SHEETS.committees).some(x=>String(x.values[3]||'').trim().toLowerCase()===email && String(x.values[8]||'Active').toLowerCase()==='active');
  if(!admin && !units.length && !committeeMember) throw new Error('This Google account is not on SCM UI’s approved reporting list. Ask the General Secretary to approve it.');
  const executive=units.length>0;
  const publicReportType=value=>/committee|one[ -]?time/i.test(String(value||''));
  const submissions=rows_(BARUCH_SHEETS.submissions).filter(x=>{
    const unit=String(x.values[3]||'').trim();
    return admin || (executive && (units.includes(unit)||publicReportType(x.values[2]))) || (!executive && String(x.values[5]||'').trim().toLowerCase()===email);
  }).map(x=>({timestamp:x.values[0],type:x.values[2],unit:x.values[3],link:x.values[6],status:x.values[7]}));
  const links=rows_(BARUCH_SHEETS.links).filter(x=>{
    const unit=String(x.values[1]||'').trim(), type=x.values[2];
    return admin || (executive && (units.includes(unit)||publicReportType(type))) || (!executive && String(x.values[4]||'').trim().toLowerCase()===email);
  }).map(x=>({unit:x.values[1],type:x.values[2],url:x.values[3]}));
  const requests=rows_(BARUCH_SHEETS.requests).filter(x=>{
    const type=x.values[1], unit=String(x.values[2]||'').trim();
    return admin || (executive && (units.includes(unit)||publicReportType(type)));
  }).filter(x=>x.values[3]).map(x=>({unit:x.values[2],type:x.values[1],url:x.values[3],deadline:x.values[4],status:x.values[6]}));
  const committees=rows_(BARUCH_SHEETS.committees).filter(x=>admin || executive || String(x.values[3]||'').trim().toLowerCase()===email).map(x=>({name:x.values[1],programme:x.values[4]}));
  const combinedLinks=links.concat(requests.filter(r=>publicReportType(r.type)));
  return {email:email,role:admin?'admin':executive?'executive':'member',units:admin?BARUCH_UNITS:units,submissions:submissions,links:combinedLinks,committees:committees};
}
function submitReport_(p) {
  const props = PropertiesService.getScriptProperties();
  const spreadsheetId = props.getProperty('BARUCH_SPREADSHEET_ID');
  if (!spreadsheetId) throw new Error('BARUCH_SPREADSHEET_ID is not configured.');
  if (!p.unit || !p.email || !p.reportLink) throw new Error('Unit, email, and report link are required.');
  const ss = SpreadsheetApp.openById(spreadsheetId);
  const sheet = ensureSheet_(BARUCH_SHEETS.submissions,['Timestamp','Request ID','Report type','Unit / Committee','Submitter name','Submitter email','Report link','Status']);
  const week = p.requestId || cycleId_(new Date(), BARUCH_CONFIG.timezone);
  const record = [new Date(),week,p.type || 'Weekly report',p.unit,p.name || '',p.email,p.reportLink,'Submitted'];
  sheet.appendRow(record);
  // Report links are tracked as references. Files remain in SCM UI Drive.
  const links = ensureSheet_(BARUCH_SHEETS.links,['ID','Unit / Committee','Report type','Link','Owner email','Created']);
  links.appendRow([Utilities.getUuid(),p.unit,p.type || 'Weekly report',p.reportLink,p.email,new Date()]);
  return {ok:true,message:'Report recorded'};
}
function setupBaruchSheets() {
  const id = PropertiesService.getScriptProperties().getProperty('BARUCH_SPREADSHEET_ID');
  if (!id) throw new Error('Set BARUCH_SPREADSHEET_ID in Script Properties first.');
  const ss = SpreadsheetApp.openById(id);
  Object.entries(BARUCH_SHEETS).forEach(([key,name])=>{
    let sh=ss.getSheetByName(name); if(!sh) sh=ss.insertSheet(name);
    const headers={settings:['Key','Value'],contacts:['Unit','Name','Email','Phone','Active'],requests:['Request ID','Type','Unit / Committee','Report link','Deadline','Reminder schedule','Status','Admin note','Created by','Created at','Recipient email'],submissions:['Timestamp','Request ID','Report type','Unit / Committee','Submitter name','Submitter email','Report link','Status'],committees:['ID','Committee','Head name','Head email','Programme','Frequency','Start date','End date','Status'],links:['ID','Unit / Committee','Report type','Link','Owner email','Created'],log:['Timestamp','Recipient','Message type','Request ID','Result'],cycles:['Week ID','Cycle start','Deadline','Cycle notice sent','Notice sent at','Status']};
    ensureSheet_(name,headers[key]);
  });
  const settings=ss.getSheetByName(BARUCH_SHEETS.settings);
  if(settings.getLastRow()===1) settings.getRange(2,1,8,2).setValues([
    ['Timezone',BARUCH_CONFIG.timezone],['Weekly deadline','Tuesday 11:59 PM'],['Weekly reminders','Thursday 9:00 PM; Monday 9:00 PM'],
    ['Other requests','Admin sets deadline and reminder dates'],['Weekly form link',''],['Google Docs template ID',''],['Weekly Drive folder',''],['Baruch Drive folder','']
  ]);
}
function weeklyFormId_() {
  const props = PropertiesService.getScriptProperties();
  const direct = String(props.getProperty('BARUCH_WEEKLY_FORM_ID') || '').trim();
  if (direct) return direct;
  const settings = settingsObject_();
  const fromSettings = String(settings['Weekly form ID'] || '').trim();
  if (fromSettings) return fromSettings;
  const link = String(settings['Weekly form edit link'] || settings['Weekly form link'] || '');
  const match = link.match(/docs\.google\.com\/forms\/d\/([^/]+)\//);
  return match ? match[1] : '';
}
function connectWeeklyForm_(input) {
  const raw = String(input || '').trim();
  if (!raw) throw new Error('Provide the weekly Google Form edit URL or form ID.');
  const match = raw.match(/docs\.google\.com\/forms\/d\/([^/]+)\//);
  const id = match ? match[1] : raw;
  let form;
  try { form = FormApp.openById(id); }
  catch (e) { throw new Error('Could not open that form. Use the form edit URL from the SCM UI Google account (the /forms/d/<ID>/edit link), not the public forms.gle short link.'); }
  const props = PropertiesService.getScriptProperties();
  props.setProperty('BARUCH_WEEKLY_FORM_ID', form.getId());
  props.setProperty('BARUCH_WEEKLY_FORM_URL', form.getPublishedUrl());
  saveSettings_({'Weekly form ID': form.getId(), 'Weekly form link': form.getPublishedUrl(), 'Weekly form edit link': form.getEditUrl()});
  installWeeklyFormTrigger();
  return {id: form.getId(), publishedUrl: form.getPublishedUrl(), editUrl: form.getEditUrl(), trigger: 'Weekly form submit trigger installed'};
}
function setupWorkspace_() {
  setupBaruchSheets();
  const s=settingsObject_();
  if(!s['Cycle notice time']) saveSettings_({'Cycle notice time':String(BARUCH_CONFIG.cycleNoticeHour).padStart(2,'0')+':00'});
  ensureWeeklyCycle_(spreadsheet_(),new Date());
  installReminderTrigger();
  const formId=weeklyFormId_();
  if(formId) { try { installWeeklyFormTrigger(); } catch (e) { /* invalid form ID is reported on connect */ } }
  return {sheets:Object.values(BARUCH_SHEETS),reminderTrigger:'Hourly trigger installed',formTrigger:formId?'Weekly form trigger installed':'Skipped: connect the live weekly form in Settings',message:'Sheets are ready. Weekly and request reminders are active.'};
}
function installWeeklyFormTrigger() {
  const id=weeklyFormId_(); if(!id) throw new Error('Connect the weekly Google Form in Settings or set BARUCH_WEEKLY_FORM_ID in Apps Script properties first.');
  ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='captureWeeklyFormResponse').forEach(t=>ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('captureWeeklyFormResponse').forForm(FormApp.openById(id)).onFormSubmit().create();
}
function captureWeeklyFormResponse(e) {
  if(!e||!e.response) throw new Error('This handler runs from the connected Google Form submit trigger.');
  const answers={}, byKey={};
  e.response.getItemResponses().forEach(item=>{
    const title=String(item.getItem().getTitle()||'').trim(), val=item.getResponse();
    answers[title]=val;
    const key=title.toLowerCase();
    if(/name\s+of\s+unit|unit\s+name|^unit$|^unit\s*\/|unit\s+reporting/.test(key) && !/head/.test(key)) byKey.unit=val;
    else if(/unit\s+head/.test(key)) byKey.name=val;
    else if(/email|mail/.test(key)) byKey.email=val;
  });
  const unit=String(byKey.unit || answers['Name of Unit'] || answers['Unit'] || 'Unknown unit').trim();
  const name=String(byKey.name || answers['Name of Unit Head/Asst. Unit Head'] || answers['Name'] || '').trim();
  const email=String(byKey.email || answers['Functional email for report copy'] || '').trim().toLowerCase();
  const week=cycleId_(e.response.getTimestamp(),BARUCH_CONFIG.timezone);
  const sh=ensureSheet_(BARUCH_SHEETS.submissions,['Timestamp','Request ID','Report type','Unit / Committee','Submitter name','Submitter email','Report link','Status']);
  const responseUrl=e.response.getEditResponseUrl()||'';
  sh.appendRow([e.response.getTimestamp(),week,'Weekly report',unit,name,email,responseUrl,'Submitted']);
  ensureSheet_(BARUCH_SHEETS.links,['ID','Unit / Committee','Report type','Link','Owner email','Created']).appendRow([Utilities.getUuid(),unit,'Weekly report',responseUrl,email,new Date()]);
}
/** Run hourly via a time-driven trigger; messages only go to complete, active contacts. */
function sendScheduledReminders() {
  const ss=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('BARUCH_SPREADSHEET_ID'));
  const now=new Date(), day=Utilities.formatDate(now,BARUCH_CONFIG.timezone,'EEEE').toUpperCase();
  const hour=Number(Utilities.formatDate(now,BARUCH_CONFIG.timezone,'H'));
  ensureWeeklyCycle_(ss,now);
  sendCycleStartNotices_(ss,now,day,hour);
  if(hour===21 && BARUCH_CONFIG.weeklyReminderDays.includes(day)) sendWeeklyReminders_(ss,now,day);
  sendDueRequestReminders_(ss,now);
}
/** Notify the 14 unit heads/assistants when a new Wednesday-Tuesday reporting cycle begins. */
function sendCycleStartNotices_(ss,now,day,hour) {
  if(day!==BARUCH_CONFIG.cycleStartDay) return;
  const settings=settingsObject_();
  const noticeHour=Number(String(settings['Cycle notice time']||BARUCH_CONFIG.cycleNoticeHour+':00').split(':')[0]);
  if(hour!==(isNaN(noticeHour)?BARUCH_CONFIG.cycleNoticeHour:noticeHour)) return;
  const cycle=ensureWeeklyCycle_(ss,now);
  const sh=ss.getSheetByName(BARUCH_SHEETS.cycles), log=ss.getSheetByName(BARUCH_SHEETS.log);
  if(String(sh.getRange(cycle.row,4).getValue()).toLowerCase()==='true') return;
  const deadline=String(sh.getRange(cycle.row,3).getValue()||''), formLink=settings['Weekly form link']||'';
  const targets=rows_(BARUCH_SHEETS.contacts).filter(x=>
    BARUCH_UNITS.includes(String(x.values[0]||'').trim()) &&
    String(x.values[4]).toLowerCase()==='true' &&
    /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(x.values[2]||'').trim()));
  targets.forEach(c=>{
    const email=String(c.values[2]).trim();
    sendMail_(email,`SCM UI weekly reporting cycle ${cycle.week} is open`,
      `Hello ${c.values[1]||'Unit Head'},\n\nA new weekly reporting cycle (${cycle.week}) has begun for ${c.values[0]}. Please submit your unit meeting report by ${deadline} (Africa/Lagos).${formLink?'\n\nWeekly report form: '+formLink:''}\n\nSCM UI Administration`);
    if(log) log.appendRow([now,email,'Weekly cycle-start notice',cycle.week,'Sent']);
  });
  sh.getRange(cycle.row,4).setValue('TRUE');
  sh.getRange(cycle.row,5).setValue(now);
  return {week:cycle.week,sent:targets.length};
}
function sendWeeklyReminders_(ss,now,day) {
  const contacts=ss.getSheetByName(BARUCH_SHEETS.contacts), submissions=ss.getSheetByName(BARUCH_SHEETS.submissions);
  if(!contacts || contacts.getLastRow()<2) return;
  const weekId=cycleId_(now,BARUCH_CONFIG.timezone);
  const sent=new Set();
  if(submissions && submissions.getLastRow()>1) submissions.getRange(2,1,submissions.getLastRow()-1,8).getValues().forEach(r=>{
    if(String(r[1])===weekId && String(r[7]).toLowerCase()==='submitted') {
      sent.add(String(r[5]).toLowerCase());
      sent.add(String(r[3]).toLowerCase());
    }
  });
  const settings=settingsObject_(), formLink=settings['Weekly form link']||'';
  const cycleSh=ss.getSheetByName(BARUCH_SHEETS.cycles);
  const cycleRow=findRow_(cycleSh,1,weekId);
  const deadline=cycleRow?String(cycleSh.getRange(cycleRow.row,3).getValue()||'Tuesday 11:59 PM'):'Tuesday 11:59 PM';
  const log=ss.getSheetByName(BARUCH_SHEETS.log);
  contacts.getRange(2,1,contacts.getLastRow()-1,5).getValues().forEach(r=>{
    const [unit,name,email,,active]=r;
    const unitName=String(unit||'').trim();
    const emailValue=String(email||'').trim().toLowerCase();
    if(!BARUCH_UNITS.includes(unitName) || String(active).toLowerCase()!=='true' || !emailValue || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(emailValue)) return;
    if(sent.has(emailValue) || sent.has(unitName.toLowerCase())) return;
    sendMail_(emailValue,`SCM UI weekly report reminder - ${unitName}`,`Hello ${name || 'Unit Head'},\n\nA gentle reminder to submit your ${unitName} weekly report by ${deadline} (Africa/Lagos).${formLink?'\n\nReport form: '+formLink:''}\n\nSCM UI Administration`);
    if(log) log.appendRow([now,emailValue,`Weekly reminder (${day})`,weekId,'Sent']);
  });
}
function sendDueRequestReminders_(ss,now) {
  const sh=ss.getSheetByName(BARUCH_SHEETS.requests), contacts=ss.getSheetByName(BARUCH_SHEETS.contacts), log=ss.getSheetByName(BARUCH_SHEETS.log);
  if(!sh||sh.getLastRow()<2||!contacts||contacts.getLastRow()<2) return;
  const bucket=Utilities.formatDate(now,BARUCH_CONFIG.timezone,'yyyy-MM-dd HH');
  sh.getRange(2,1,sh.getLastRow()-1,Math.min(sh.getLastColumn(),10)).getValues().forEach(r=>{
    if(String(r[6]).toLowerCase()==='closed') return;
    let dates=[]; try { dates=JSON.parse(r[5]||'[]'); } catch(e) { dates=String(r[5]||'').split(','); }
    const due=dates.some(x=>{const d=new Date(String(x).replace(' ','T')); return !isNaN(d.getTime())&&Utilities.formatDate(d,BARUCH_CONFIG.timezone,'yyyy-MM-dd HH')===bucket;});
    if(!due) return;
    const requestId=String(r[0]), already=log&&log.getLastRow()>1&&log.getRange(2,1,log.getLastRow()-1,5).getValues().some(x=>String(x[3])===requestId&&String(x[4])===bucket);
    if(already) return;
    const unit=String(r[2]), targets=contacts.getRange(2,1,contacts.getLastRow()-1,5).getValues().filter(c=>String(c[0])===unit&&String(c[4]).toLowerCase()==='true'&&c[2]);
    targets.forEach(c=>sendMail_(String(c[2]),`SCM UI reminder — ${r[1]} for ${unit}`,`Hello ${c[1]||'SCM UI contact'},\n\nA reminder to submit the ${String(r[1]).toLowerCase()} for ${unit}.${r[4]?' Deadline: '+r[4]+'.':''}${r[3]?'\n\nReport link: '+r[3]:''}\n\nSCM UI Administration`));
    if(log) log.appendRow([now,targets.map(c=>c[2]).join(', '),'Scheduled request reminder',requestId,bucket]);
  });
}
function installReminderTrigger() {
  ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='sendScheduledReminders').forEach(t=>ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sendScheduledReminders').timeBased().everyHours(1).create();
}
/** Run once from Apps Script while signed in to SCM UI's Google account. */
function createWeeklyUnitReportForm() {
  const form=FormApp.create('SCM UI Weekly Unit Report');
  form.setDescription('Student Christian Movement, University of Ibadan (SCM UI)\nWeekly unit meeting report. Complete one response for the reporting week.');
  form.setConfirmationMessage('Your weekly unit report has been received. Thank you for serving SCM UI.');
  form.setCollectEmail(false);
  form.addTextItem().setTitle('Name of Unit Head/Asst. Unit Head').setHelpText('Enter the name(s) of the unit head and assistant unit head.').setRequired(true);
  form.addListItem().setTitle('Name of Unit').setChoiceValues(BARUCH_UNITS).setRequired(true);
  form.addTextItem().setTitle('Number of Unit Members').setValidation(FormApp.createTextValidation().requireNumberGreaterThanOrEqualTo(0).build()).setRequired(true);
  form.addTextItem().setTitle('Number of Permissible Absentees').setValidation(FormApp.createTextValidation().requireNumberGreaterThanOrEqualTo(0).build()).setRequired(true);
  form.addTextItem().setTitle('Number of Non-Permissible Absentees').setValidation(FormApp.createTextValidation().requireNumberGreaterThanOrEqualTo(0).build()).setRequired(true);
  form.addParagraphTextItem().setTitle('Agenda').setHelpText('Summarise the meeting agenda, discussion, decisions, and follow-up actions.').setRequired(true);
  form.addParagraphTextItem().setTitle('Unit(s) currently serving in').setHelpText('List the units or service areas your unit is currently serving in.').setRequired(true);
  form.addTimeItem().setTitle('Time Started').setRequired(true);
  form.addTimeItem().setTitle('Time Ended').setRequired(true);
  form.addDateItem().setTitle('Date of Unit Meeting').setIncludesYear(true).setRequired(true);
  form.addTextItem().setTitle('Functional email for report copy').setHelpText('Enter the active functional email address for this report.').setValidation(FormApp.createTextValidation().requireTextIsEmail().build()).setRequired(true);
  form.addTextItem().setTitle('Reporting Week').setHelpText('Enter the week number or reporting period label used by SCM UI.').setRequired(true);
  form.addTextItem().setTitle('Number of Members Present').setValidation(FormApp.createTextValidation().requireNumberGreaterThanOrEqualTo(0).build()).setRequired(true);
  const props=PropertiesService.getScriptProperties();
  props.setProperty('BARUCH_WEEKLY_FORM_ID',form.getId());
  props.setProperty('BARUCH_WEEKLY_FORM_URL',form.getPublishedUrl());
  const ssId=props.getProperty('BARUCH_SPREADSHEET_ID');
  if(ssId){const ss=SpreadsheetApp.openById(ssId);const sh=ss.getSheetByName(BARUCH_SHEETS.settings)||ss.insertSheet(BARUCH_SHEETS.settings);if(sh.getLastRow()===0)sh.appendRow(['Key','Value']);sh.appendRow(['Weekly form link',form.getPublishedUrl()]);sh.appendRow(['Weekly form edit link',form.getEditUrl()]);}
  Logger.log('Public form URL: '+form.getPublishedUrl());
  Logger.log('Edit form URL: '+form.getEditUrl());
  return {id:form.getId(),publishedUrl:form.getPublishedUrl(),editUrl:form.getEditUrl()};
}
function json_(data) { return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON); }
