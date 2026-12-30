/** Baruch backend foundation. Deploy as a web app from SCM UI's owned account. */
const BARUCH_UNITS = ['Transport Unit','Academic Unit','Bible Study Unit','Hallelujah Choir','Deliverance Theatre Group','Library Unit','Newbreed House','Publication and Publicity Unit','Prayer Unit','Technical Unit','Ushering Unit','Evangelism Unit','School Visitation and Child Evangelism Unit','Counselling and Follow-up unit'];
const BARUCH_SHEETS = { settings:'Settings', contacts:'Contacts', requests:'Report Requests', submissions:'Submissions', committees:'Committees', links:'Report Links', log:'Notification Log', cycles:'Weekly Cycles' };
const BARUCH_CONFIG = {
  timezone: 'Africa/Lagos',
  weeklyDeadlineDay: 'TUESDAY', weeklyDeadlineTime: '23:59',
  weeklyReminderDays: ['THURSDAY','MONDAY'], weeklyReminderTime: '21:00',
  cycleStartDay: 'WEDNESDAY', cycleNoticeHour: 9
};
/** A weekly reporting cycle runs Wednesday 00:00 until the configured deadline (default Tuesday 23:59, Africa/Lagos). */
const BARUCH_DAYS = ['SUNDAY','MONDAY','TUESDAY','WEDNESDAY','THURSDAY','FRIDAY','SATURDAY'];
const BARUCH_CYCLE_BACK = { WEDNESDAY:0, THURSDAY:1, FRIDAY:2, SATURDAY:3, SUNDAY:4, MONDAY:5, TUESDAY:6 };
function normalizeDay_(v,fallback) {
  const s=String(v||'').trim().toUpperCase().split(/\s+/)[0].replace(/DAY$/,'');
  return BARUCH_DAYS.find(d=>s.length>=3 && d.startsWith(s)) || fallback;
}
function normalizeTime_(v,fallback) {
  const raw=String(v||'').trim();
  const m=raw.match(/^(\d{1,2}):(\d{2})(?:\s*(AM|PM))?$/i);
  if(!m) return fallback;
  let h=Number(m[1]), min=Number(m[2]);
  if(m[3]) { if(h<1||h>12||min>59) return fallback; h=(h%12)+(m[3].toUpperCase()==='PM'?12:0); }
  if(h>23||min>59) return fallback;
  return String(h).padStart(2,'0')+':'+String(min).padStart(2,'0');
}
function parseWeeklySchedule_(settings) {
  const s=settings||settingsObject_();
  const raw=String(s['Weekly reminder schedule']||s['Weekly reminders']||'THURSDAY 21:00; MONDAY 21:00');
  const reminders=raw.split(/[;\n]+/).map(x=>x.trim()).filter(Boolean).map(x=>{
    const p=x.split(/\s+/), day=normalizeDay_(p[0],''), time=normalizeTime_(p.slice(1).join(' '),'21:00');
    return day?{day:day,time:time,hour:Number(time.split(':')[0]),minute:Number(time.split(':')[1])}:null;
  }).filter(Boolean);
  const cycleTime=normalizeTime_(s['Cycle notice time'],String(BARUCH_CONFIG.cycleNoticeHour).padStart(2,'0')+':00');
  const legacyDeadline=String(s['Weekly deadline']||'Tuesday 11:59 PM').trim().split(/\s+/).slice(1).join(' ');
  return {deadlineDay:normalizeDay_(s['Weekly deadline day']||s['Weekly deadline'],'TUESDAY'),
    deadlineTime:normalizeTime_(s['Weekly deadline time']||legacyDeadline,'23:59'),
    reminders:reminders,cycleNoticeTime:cycleTime,cycleNoticeHour:Number(cycleTime.split(':')[0]),
    paused:String(s['Notifications paused']||'').toLowerCase()==='true'};
}
function formatDayTime_(day,time) {
  const h=Number(time.split(':')[0]), m=Number(time.split(':')[1]);
  return day.charAt(0)+day.slice(1).toLowerCase()+' '+(h%12||12)+':'+String(m).padStart(2,'0')+' '+(h>=12?'PM':'AM');
}
function cycleStart_(date,tz) {
  const day=Utilities.formatDate(date,tz,'EEEE').toUpperCase();
  return new Date(date.getTime()-(BARUCH_CYCLE_BACK[day]||0)*86400000);
}
function cycleId_(date,tz) { return Utilities.formatDate(cycleStart_(date,tz),tz,"YYYY-'W'ww"); }
function cycleCellText_(sh,row,col,format) {
  const value=sh.getRange(row,col).getValue();
  if(value instanceof Date) return Utilities.formatDate(value,BARUCH_CONFIG.timezone,format);
  return String(value||sh.getRange(row,col).getDisplayValue()||'');
}
function cycleDeadline_(start,tz,sched) {
  const startDay=Utilities.formatDate(start,tz,'EEEE').toUpperCase();
  const diff=(BARUCH_DAYS.indexOf(sched.deadlineDay)-BARUCH_DAYS.indexOf(startDay)+7)%7;
  const base=Utilities.parseDate(Utilities.formatDate(start,tz,'yyyy-MM-dd')+' '+sched.deadlineTime,tz,'yyyy-MM-dd HH:mm');
  return Utilities.formatDate(new Date(base.getTime()+diff*86400000),tz,'yyyy-MM-dd HH:mm');
}
function ensureWeeklyCycle_(ss,now,sched) {
  const tz=BARUCH_CONFIG.timezone, week=cycleId_(now,tz), s=sched||parseWeeklySchedule_();
  const sh=ensureSheet_(BARUCH_SHEETS.cycles,['Week ID','Cycle start','Deadline','Cycle notice sent','Notice sent at','Status']);
  const found=findRow_(sh,1,week);
  if(found) return {row:found.row,week:week};
  const start=cycleStart_(now,tz);
  sh.appendRow([week,Utilities.formatDate(start,tz,'yyyy-MM-dd'),cycleDeadline_(start,tz,s),'FALSE','','Open']);
  return {row:sh.getLastRow(),week:week};
}
function weeklyCompliance_(ss,now) {
  const sched=parseWeeklySchedule_(), cycle=ensureWeeklyCycle_(ss,now,sched);
  const sh=ss.getSheetByName(BARUCH_SHEETS.cycles);
  const deadline=cycleCellText_(sh,cycle.row,3,'yyyy-MM-dd HH:mm');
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
  return {week:cycle.week,cycleStart:cycleCellText_(sh,cycle.row,2,'yyyy-MM-dd'),deadline:deadline,noticeSent:noticeSent,
    paused:sched.paused,schedule:{deadlineDay:sched.deadlineDay,deadlineTime:sched.deadlineTime,cycleNoticeTime:sched.cycleNoticeTime,
      reminders:sched.reminders.map(r=>({day:r.day,time:r.time}))},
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
    const adminOnly = ['adminData','setupWorkspace','connectWeeklyForm','createRequest','updateRequest','deleteRequest','saveContacts','saveCommittee','deleteCommittee','archiveReport','saveReportLink','deleteReportLink','saveSettings','setNotificationsPaused','sendReminder','saveAdminNote'];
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
      case 'archiveReport': result = archiveReport_(payload); break;
      case 'saveReportLink': result = saveReportLink_(payload.link || {}); break;
      case 'deleteReportLink': result = deleteRowById_(BARUCH_SHEETS.links, 1, payload.id); break;
      case 'saveSettings': result = saveSettings_(payload.settings || {}); break;
      case 'setNotificationsPaused': result = setNotificationsPaused_(payload.paused===true); break;
      case 'sendReminder': result = sendRequestReminder_(payload.id); break;
      case 'saveAdminNote': result = saveAdminNote_(payload.id, payload.note || ''); break;
      default: throw new Error('Unknown action');
    }
    if(payload.action==='adminData' && result) result.adminEmail=identity.email;
    return json_({ok:true,email:identity.email,result:result});
  } catch (err) {
    const raw=String(err||'');
    if(/MailApp|send_mail|ScriptApp|authorization|required permissions/i.test(raw)) {
      return json_({ok:false,error:'Email authorization is missing. Open Apps Script, run authorizeBaruchIntegrations, and approve Gmail/Mail permissions.'});
    }
    if(/n'est pas autorisé|n[’']êtes pas autorisé|Exception/i.test(raw)) {
      return json_({ok:false,error:'Apps Script authorization is missing or incomplete. Open Apps Script, review permissions, and allow access.'});
    }
    return json_({ok:false,error:raw.replace(/^Exception:\\s*/i,'')});
  }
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
  const ss=spreadsheet_(), settings=settingsObject_(), schedule=parseWeeklySchedule_(settings);
  settings['Weekly deadline day']=schedule.deadlineDay;
  settings['Weekly deadline time']=schedule.deadlineTime;
  settings['Weekly reminder schedule']=schedule.reminders.map(x=>x.day+' '+x.time).join('; ');
  settings['Cycle notice time']=schedule.cycleNoticeTime;
  settings['Notifications paused']=schedule.paused?'TRUE':'FALSE';
  const driveRoot=PropertiesService.getScriptProperties().getProperty('BARUCH_DRIVE_FOLDER_ID');
  if(driveRoot&&!settings['Baruch Drive folder']) settings['Baruch Drive folder']='https://drive.google.com/drive/folders/'+driveRoot;
  return {requests:rows_(BARUCH_SHEETS.requests).map(x=>{const recipientText=String(x.values[10]||'');return{id:String(x.values[0]),type:x.values[1],unit:x.values[2],link:x.values[3],deadline:x.values[4],reminders:x.values[5],status:x.values[6],note:x.values[7]||'',email:recipientText,recipientEmails:recipientText.split(/[,;]+/).map(s=>s.trim()).filter(Boolean),reportName:x.values[11]||'',folderUrl:x.values[13]||'',row:x.row};}),
    submissions:rows_(BARUCH_SHEETS.submissions).map(x=>({timestamp:x.values[0],requestId:x.values[1],type:x.values[2],unit:x.values[3],name:x.values[4],email:x.values[5],link:x.values[6],status:x.values[7]})),
    contacts:rows_(BARUCH_SHEETS.contacts).map(x=>({unit:x.values[0],name:x.values[1],email:x.values[2],phone:x.values[3],active:String(x.values[4]).toLowerCase()==='true'})),
    committees:rows_(BARUCH_SHEETS.committees).map(x=>({id:String(x.values[0]),name:x.values[1],head:x.values[2],email:x.values[3],programme:x.values[4],frequency:x.values[5],start:x.values[6],end:x.values[7],status:x.values[8],link:x.values[9]||'',reminders:x.values[10]||'',archiveUrl:x.values[11]||'',folderUrl:x.values[9]||''})),
    links:rows_(BARUCH_SHEETS.links).map(x=>({id:String(x.values[0]),unit:x.values[1],type:x.values[2],url:x.values[3],owner:x.values[4],created:x.values[5]})),
    settings:settings,units:BARUCH_UNITS,
    cycles:rows_(BARUCH_SHEETS.cycles).map(x=>({week:String(x.values[0]),start:x.values[1],deadline:x.values[2],noticeSent:String(x.values[3]).toLowerCase()==='true',status:x.values[5]})),
    compliance:weeklyCompliance_(spreadsheet_(),new Date())};
}
function settingsObject_() {
  const sh=spreadsheet_().getSheetByName(BARUCH_SHEETS.settings), out={};
  if(sh && sh.getLastRow()>1) sh.getRange(2,1,sh.getLastRow()-1,2).getValues().forEach(r=>out[String(r[0])]=r[1]);
  return out;
}
function requestHeaders_() { return ['Request ID','Type','Unit / Committee','Report link','Deadline','Reminder schedule','Status','Admin note','Created by','Created at','Recipient email','Report name','Drive folder ID','Drive folder link']; }
function driveFolderId_(value) {
  const raw=String(value||'').trim();
  const match=raw.match(/(?:folders\/|id=)([a-zA-Z0-9_-]+)/);
  return match?match[1]:/^[a-zA-Z0-9_-]{10,}$/.test(raw)?raw:'';
}
function oneTimeReportsRoot_() {
  const settings=settingsObject_(), props=PropertiesService.getScriptProperties();
  const parentId=props.getProperty('BARUCH_DRIVE_FOLDER_ID')||driveFolderId_(settings['Baruch Drive folder']);
  if(!parentId) throw new Error('Configure the SCM UI Baruch Drive folder URL in Admin > Settings before creating one-time report folders.');
  const parent=DriveApp.getFolderById(parentId);
  const matches=parent.getFoldersByName('One time reports');
  return matches.hasNext()?matches.next():parent.createFolder('One time reports');
}
/** Run once from Apps Script after the Baruch Drive parent URL is configured. */
function initializeOneTimeReportsFolder() {
  const folder=oneTimeReportsRoot_();
  // Exercise the required write access during setup so later report-folder creation won't fail unexpectedly.
  folder.setName(folder.getName());
  saveSettings_({'One time reports folder':folder.getUrl()});
  return {id:folder.getId(),url:folder.getUrl()};
}
/** Run once in the Apps Script editor to authorize Drive writes and external token verification. */
function authorizeBaruchIntegrations() {
  const folder=oneTimeReportsRoot_();
  folder.setName(folder.getName());
  const response=UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=invalid',{muteHttpExceptions:true});
  // Trigger MailApp authorization explicitly; no email is sent during this check.
  const subject='Baruch authorization check', body='If you receive this message, the Baruch mail scope is active.';
  void subject; void body;
  const result={driveFolder:folder.getUrl(),externalRequestStatus:response.getResponseCode(),mailScope:'script.send_mail declared'};
  Logger.log(JSON.stringify(result));
  return result;
}
function authorizeMailAndTestRecipient(recipient) {
  const email=String(recipient||'').trim();
  if(!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('Provide a valid test recipient email.');
  MailApp.sendEmail({to:email,subject:'SCM UI Baruch mail authorization',body:'Baruch mail authorization is active. No report was created.',name:'SCM UI Baruch Reports'});
  return {sent:email};
}
function createOneTimeReportFolder_(reportName,folderId) {
  const parent=oneTimeReportsRoot_();
  if(folderId) {
    try { const folder=DriveApp.getFolderById(folderId); folder.setName(reportName); return folder; }
    catch(e) { /* create a replacement folder if the saved one was removed */ }
  }
  return parent.createFolder(reportName);
}
function recipientEmails_(p) {
  const raw=Array.isArray(p.recipientEmails)?p.recipientEmails:[String(p.email||p.recipientEmails||'')];
  const emails=[...new Set(raw.flatMap(v=>String(v||'').split(/[,;]+/)).map(v=>v.trim().toLowerCase()).filter(v=>/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v)))];
  if(!emails.length) throw new Error('Select at least one executive recipient.');
  return emails;
}
function createRequest_(p, actor) {
  if(!p.unit || !p.type) throw new Error('Report type and unit or committee are required.');
  const isOneTime=/one[ -]?time/i.test(String(p.type));
  const reportName=String(p.reportName||'').trim();
  if(isOneTime&&!reportName) throw new Error('Give this one-time report a name.');
  if(reportName.length>150) throw new Error('Report names must be 150 characters or fewer.');
  const sh=ensureSheet_(BARUCH_SHEETS.requests,requestHeaders_());
  const id=Utilities.getUuid();
  let folder=null;
  if(isOneTime) folder=createOneTimeReportFolder_(reportName,'');
  const emails=recipientEmails_(p);
  sh.appendRow([id,p.type,p.unit,p.link||'',p.deadline||'',JSON.stringify(p.reminders||[]),'Open',p.note||'',actor,new Date(),emails.join(', '),reportName,folder?folder.getId():'',folder?folder.getUrl():'']);
  emails.forEach(email=>sendMail_(email,`SCM UI ${p.type} request - ${reportName||p.unit}`,`Hello ${p.name||''},\n\nSCM UI is requesting a ${p.type.toLowerCase()}${reportName?' “'+reportName+'”':''} for ${p.unit}.${p.deadline?' Please submit by '+p.deadline+'.':''}${p.link?'\n\nReport link: '+p.link:''}${folder?'\n\nReport folder: '+folder.getUrl():''}\n\nSCM UI Administration`));
  return {id:id,reportName:reportName,folderUrl:folder?folder.getUrl():'',recipientCount:emails.length};
}
function updateRequest_(p) {
  const sh=spreadsheet_().getSheetByName(BARUCH_SHEETS.requests); if(!sh) throw new Error('Requests sheet is missing.');
  const found=findRow_(sh,1,p.id); if(!found) throw new Error('Request not found.');
  ensureSheet_(BARUCH_SHEETS.requests,requestHeaders_());
  const row=found.row, old=sh.getRange(row,1,1,sh.getLastColumn()).getValues()[0];
  const type=p.type!==undefined?p.type:old[1], unit=p.unit!==undefined?p.unit:old[2];
  const reportName=p.reportName!==undefined?String(p.reportName||'').trim():String(old[11]||'');
  const isOneTime=/one[ -]?time/i.test(String(type));
  if(isOneTime&&!reportName) throw new Error('Give this one-time report a name.');
  if(reportName.length>150) throw new Error('Report names must be 150 characters or fewer.');
  let folderId=String(old[12]||''), folderUrl=String(old[13]||'');
  if(isOneTime && (reportName!==String(old[11]||'')||!folderId)) {
    const folder=createOneTimeReportFolder_(reportName,folderId);
    folderId=folder.getId(); folderUrl=folder.getUrl();
  }
  const emails=recipientEmails_(p);
  const next=[type,unit,p.link!==undefined?p.link:old[3],p.deadline!==undefined?p.deadline:old[4],p.reminders!==undefined?JSON.stringify(p.reminders):old[5],p.status!==undefined?p.status:old[6],p.note!==undefined?p.note:old[7],old[8],old[9],emails.join(', '),reportName,folderId,folderUrl];
  sh.getRange(row,2,1,next.length).setValues([next]);
  return {id:p.id,reportName:reportName,folderUrl:folderUrl};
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
function saveCommittee_(c) {
  const sh=ensureSheet_(BARUCH_SHEETS.committees,['ID','Committee','Head name','Head email','Programme','Reminder frequency','Start date','End date','Status','Progress folder link','Reminder schedule','Archive folder link']);
  if(!c.name) throw new Error('Committee name is required.');
  let email=String(c.email||'').trim().toLowerCase(), head=String(c.head||'').trim();
  if(email&&!head) { const contact=rows_(BARUCH_SHEETS.contacts).find(x=>String(x.values[2]||'').trim().toLowerCase()===email); if(contact) head=String(contact.values[1]||'').trim(); }
  if(!email||!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('Select a valid executive email for the committee head.');
  const status=String(c.status||'Active'), reminders=String(c.reminders||'').trim();
  const id=c.id||Utilities.getUuid(), f=findRow_(sh,1,id);
  const row=[id,c.name,head,email,c.programme||'',c.frequency||'Weekly',c.start||'',c.end||'',status,c.link||'',reminders,c.archiveUrl||''];
  if(f) sh.getRange(f.row,1,1,row.length).setValues([row]); else sh.appendRow(row);
  if(c.link&&status==='Active') sendMail_(email,`SCM UI committee progress reminder - ${c.name}`,`Hello ${head||'Committee head'},\n\nPlease update the ${c.name} progress report in the committee Drive folder:${c.link?'\n'+c.link:''}${reminders?'\n\nScheduled reminders: '+reminders:''}\n\nSCM UI Administration`);
  return {id:id};
}
function archiveReport_(p) {
  const type=String(p.type||'').trim(), name=String(p.name||'').trim(), link=String(p.link||'').trim(), archiveLink=String(p.archiveLink||'').trim();
  if(!type||!name||!link||!archiveLink) throw new Error('Type, name, progress/report link, and archive folder link are required.');
  const links=ensureSheet_(BARUCH_SHEETS.links,['ID','Unit / Committee','Report type','Link','Owner email','Created']);
  links.appendRow([Utilities.getUuid(),name,type+' archive',link,String(p.email||''),new Date()]);
  if(type==='Committee') {
    const sh=spreadsheet_().getSheetByName(BARUCH_SHEETS.committees), f=sh&&findRow_(sh,1,p.id);
    if(f) { sh.getRange(f.row,9).setValue('Ended'); sh.getRange(f.row,12).setValue(archiveLink); }
  }
  if(type==='One-time report') {
    const sh=spreadsheet_().getSheetByName(BARUCH_SHEETS.requests), f=sh&&findRow_(sh,1,p.id);
    if(f) { sh.getRange(f.row,7).setValue('Archived'); sh.getRange(f.row,13).setValue(driveFolderId_(archiveLink)); sh.getRange(f.row,14).setValue(archiveLink); }
  }
  return {archived:true,type:type,name:name,archiveLink:archiveLink};
}
function saveReportLink_(l) { const sh=ensureSheet_(BARUCH_SHEETS.links,['ID','Unit / Committee','Report type','Link','Owner email','Created']); if(!l.unit||!l.url) throw new Error('A unit or committee and report URL are required.'); const id=l.id||Utilities.getUuid(); const f=findRow_(sh,1,id); const row=[id,l.unit,l.type||'Report link',l.url,l.email||'',l.created||new Date()]; if(f) sh.getRange(f.row,1,1,row.length).setValues([row]); else sh.appendRow(row); return {id:id}; }
function saveSettings_(settings) {
  const allowed=['Weekly deadline day','Weekly deadline time','Weekly reminder schedule','Cycle notice time','Notifications paused','Weekly form link','Weekly Drive folder','Baruch Drive folder','One time reports folder','Google Docs template ID'];
  const incoming={};
  Object.keys(settings||{}).forEach(key=>{if(allowed.includes(key)) incoming[key]=settings[key];});
  if(incoming['Weekly deadline day']!==undefined) incoming['Weekly deadline day']=normalizeDay_(incoming['Weekly deadline day'],'TUESDAY');
  if(incoming['Weekly deadline time']!==undefined) incoming['Weekly deadline time']=normalizeTime_(incoming['Weekly deadline time'],'23:59');
  if(incoming['Cycle notice time']!==undefined) incoming['Cycle notice time']=normalizeTime_(incoming['Cycle notice time'],'09:00');
  if(incoming['Weekly reminder schedule']!==undefined) {
    const entries=String(incoming['Weekly reminder schedule']).split(/[;\n]+/).map(x=>x.trim()).filter(Boolean);
    if(!entries.length||entries.some(x=>{const p=x.split(/\s+/);return !normalizeDay_(p[0],'')||!normalizeTime_(p.slice(1).join(' '),'');})) throw new Error('Use DAY HH:MM for each reminder, separated by semicolons; for example THURSDAY 21:00; MONDAY 21:00.');
    const parsed=parseWeeklySchedule_(Object.assign(settingsObject_(),incoming));
    if(!parsed.reminders.length) throw new Error('Add at least one reminder as DAY HH:MM, for example THURSDAY 21:00; MONDAY 21:00.');
    incoming['Weekly reminder schedule']=parsed.reminders.map(x=>x.day+' '+x.time).join('; ');
    incoming['Weekly reminders']=parsed.reminders.map(x=>formatDayTime_(x.day,x.time)).join('; ');
  }
  if(incoming['Weekly deadline day']!==undefined||incoming['Weekly deadline time']!==undefined) {
    const parsed=parseWeeklySchedule_(Object.assign(settingsObject_(),incoming));
    incoming['Weekly deadline']=formatDayTime_(parsed.deadlineDay,parsed.deadlineTime);
  }
  const sh=ensureSheet_(BARUCH_SHEETS.settings,['Key','Value']);
  Object.keys(incoming).forEach(key=>{
    const vals=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,2).getValues():[];
    const idx=vals.findIndex(r=>String(r[0])===key);
    if(idx>=0) sh.getRange(idx+2,2).setValue(incoming[key]); else sh.appendRow([key,incoming[key]]);
  });
  if(incoming['Weekly deadline day']!==undefined||incoming['Weekly deadline time']!==undefined) {
    const sched=parseWeeklySchedule_(settingsObject_()), cycle=ensureWeeklyCycle_(spreadsheet_(),new Date(),sched), cs=spreadsheet_().getSheetByName(BARUCH_SHEETS.cycles);
    const start=Utilities.parseDate(cycleCellText_(cs,cycle.row,2,'yyyy-MM-dd'),BARUCH_CONFIG.timezone,'yyyy-MM-dd');
    cs.getRange(cycle.row,3).setValue(cycleDeadline_(start,BARUCH_CONFIG.timezone,sched));
  }
  return settingsObject_();
}
function setNotificationsPaused_(paused) {
  saveSettings_({'Notifications paused':paused?'TRUE':'FALSE'});
  return {paused:paused};
}
function sendMail_(to,subject,body) { MailApp.sendEmail({to:to,subject:subject,body:body,name:'SCM UI Baruch Reports'}); }
function sendRequestReminder_(id) {
  const sh=spreadsheet_().getSheetByName(BARUCH_SHEETS.requests), f=sh&&findRow_(sh,1,id);
  if(!f) throw new Error('Request not found.');
  const r=sh.getRange(f.row,1,1,sh.getLastColumn()).getValues()[0], unit=r[2];
  const explicit=String(r[10]||'').split(/[,;]+/).map(x=>x.trim()).filter(Boolean);
  if(!explicit.length) throw new Error('No recipient emails are listed for this request.');
  explicit.forEach(email=>sendMail_(email,`Reminder: SCM UI ${r[1]} — ${r[11]||unit}`,`A reminder to submit ${r[11]?'“'+r[11]+'”':'the '+String(r[1]).toLowerCase()} for ${unit}.${r[4]?' Deadline: '+r[4]+'.':''}${r[3]?`\n\nReport link: `+r[3]:''}`));
  return {sent:explicit.length};
}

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
    const headers={settings:['Key','Value'],contacts:['Unit','Name','Email','Phone','Active'],requests:requestHeaders_(),submissions:['Timestamp','Request ID','Report type','Unit / Committee','Submitter name','Submitter email','Report link','Status'],committees:['ID','Committee','Head name','Head email','Programme','Reminder frequency','Start date','End date','Status','Progress folder link','Reminder schedule','Archive folder link'],links:['ID','Unit / Committee','Report type','Link','Owner email','Created'],log:['Timestamp','Recipient','Message type','Request ID','Result'],cycles:['Week ID','Cycle start','Deadline','Cycle notice sent','Notice sent at','Status']};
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
  return {sheets:Object.values(BARUCH_SHEETS),reminderTrigger:'Five-minute trigger installed',formTrigger:formId?'Weekly form trigger installed':'Skipped: connect the live weekly form in Settings',message:'Sheets are ready. Weekly and request reminders follow the configured schedule and pause controls.'};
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
/** Run every five minutes; each configured weekly slot is idempotent and submission-aware. */
function sendScheduledReminders() {
  const ss=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('BARUCH_SPREADSHEET_ID'));
  const now=new Date(), day=Utilities.formatDate(now,BARUCH_CONFIG.timezone,'EEEE').toUpperCase();
  const schedule=parseWeeklySchedule_(settingsObject_());
  ensureWeeklyCycle_(ss,now,schedule);
  if(!schedule.paused) {
    sendCycleStartNotices_(ss,now,day,schedule);
    schedule.reminders.filter(r=>r.day===day&&isScheduledTimeDue_(now,r.time)).forEach(r=>sendWeeklyReminders_(ss,now,r));
  }
  // One-time request reminders remain independent of the weekly-season pause.
  sendDueRequestReminders_(ss,now);
}
function isScheduledTimeDue_(now,time) {
  const actual=Number(Utilities.formatDate(now,BARUCH_CONFIG.timezone,'H'))*60+Number(Utilities.formatDate(now,BARUCH_CONFIG.timezone,'m'));
  const target=Number(time.split(':')[0])*60+Number(time.split(':')[1]);
  // Five-minute time triggers can be delayed; use a short catch-up window and log each slot once.
  return actual>=target && actual<target+10;
}
/** Notify the 14 unit heads/assistants once when a new Wednesday-Tuesday reporting cycle begins. */
function sendCycleStartNotices_(ss,now,day,schedule) {
  if(day!==BARUCH_CONFIG.cycleStartDay || !isScheduledTimeDue_(now,schedule.cycleNoticeTime)) return;
  const settings=settingsObject_(), cycle=ensureWeeklyCycle_(ss,now);
  const sh=ss.getSheetByName(BARUCH_SHEETS.cycles), log=ss.getSheetByName(BARUCH_SHEETS.log);
  if(String(sh.getRange(cycle.row,4).getValue()).toLowerCase()==='true') return;
  const deadline=cycleCellText_(sh,cycle.row,3,'yyyy-MM-dd HH:mm'), formLink=settings['Weekly form link']||'';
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
function sendWeeklyReminders_(ss,now,reminder) {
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
  const deadline=cycleRow?cycleCellText_(cycleSh,cycleRow.row,3,'yyyy-MM-dd HH:mm'):'Tuesday 23:59';
  const log=ss.getSheetByName(BARUCH_SHEETS.log), label=`Weekly reminder (${reminder.day} ${reminder.time})`;
  const alreadySent=new Set();
  if(log&&log.getLastRow()>1) log.getRange(2,1,log.getLastRow()-1,5).getValues().forEach(x=>{
    if(String(x[2])===label&&String(x[3])===weekId&&String(x[4])==='Sent') alreadySent.add(String(x[1]).toLowerCase());
  });
  contacts.getRange(2,1,contacts.getLastRow()-1,5).getValues().forEach(r=>{
    const [unit,name,email,,active]=r;
    const unitName=String(unit||'').trim();
    const emailValue=String(email||'').trim().toLowerCase();
    if(!BARUCH_UNITS.includes(unitName) || String(active).toLowerCase()!=='true' || !emailValue || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(emailValue)) return;
    if(sent.has(emailValue) || sent.has(unitName.toLowerCase()) || alreadySent.has(emailValue)) return;
    sendMail_(emailValue,`SCM UI weekly report reminder - ${unitName}`,`Hello ${name || 'Unit Head'},\n\nA gentle reminder to submit your ${unitName} weekly report by ${deadline} (Africa/Lagos).${formLink?'\n\nReport form: '+formLink:''}\n\nSCM UI Administration`);
    if(log) log.appendRow([now,emailValue,label,weekId,'Sent']);
  });
}
function reminderDate_(value) {
  if(value instanceof Date) return value;
  const raw=String(value||'').trim(), m=raw.match(/^(\d{4})-(\d{2})-(\d{2})[T ](\d{2}):(\d{2})/);
  if(m) return Utilities.parseDate(`${m[1]}-${m[2]}-${m[3]} ${m[4]}:${m[5]}`,BARUCH_CONFIG.timezone,'yyyy-MM-dd HH:mm');
  const parsed=new Date(raw);
  return isNaN(parsed.getTime())?null:parsed;
}
function sendDueRequestReminders_(ss,now) {
  const sh=ss.getSheetByName(BARUCH_SHEETS.requests), contacts=ss.getSheetByName(BARUCH_SHEETS.contacts), log=ss.getSheetByName(BARUCH_SHEETS.log);
  if(!sh||sh.getLastRow()<2||!contacts||contacts.getLastRow()<2) return;
  const tz=BARUCH_CONFIG.timezone, nowMinute=Number(Utilities.formatDate(now,tz,'m'));
  const bucket=Utilities.formatDate(now,tz,'yyyy-MM-dd HH')+':'+String(Math.floor(nowMinute/5)*5).padStart(2,'0');
  const committeeSh=ss.getSheetByName(BARUCH_SHEETS.committees);
  if(committeeSh&&committeeSh.getLastRow()>1) {
    committeeSh.getRange(2,1,committeeSh.getLastRow()-1,12).getValues().forEach(r=>{
      if(String(r[8]).toLowerCase()!=='active') return;
      const start=reminderDate_(r[6]), end=reminderDate_(r[7]);
      if(start&&now.getTime()<start.getTime()) return;
      if(end&&now.getTime()>end.getTime()) return;
      let reminders=[]; try { reminders=JSON.parse(r[10]||'[]'); } catch(e) { reminders=String(r[10]||'').split(/[,;]+/).map(x=>x.trim()).filter(Boolean); }
      const due=reminders.some(x=>{const d=reminderDate_(x),delta=d?now.getTime()-d.getTime():-1;return delta>=0&&delta<10*60*1000;});
      if(!due||!r[3]||!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(r[3]))) return;
      const key='Committee '+String(r[0])+' '+bucket;
      const already=log&&log.getLastRow()>1&&log.getRange(2,1,log.getLastRow()-1,5).getValues().some(x=>String(x[3])===key);
      if(already) return;
      sendMail_(String(r[3]),`SCM UI committee progress reminder - ${r[1]}`,`Hello ${r[2]||'Committee head'},\n\nPlease update the ${r[1]} progress report in the shared Drive folder.${r[9]?'\n\nProgress folder: '+r[9]:''}\n\nSCM UI Administration`);
      if(log) log.appendRow([now,String(r[3]),'Committee progress reminder',key,'Sent']);
    });
  }
  sh.getRange(2,1,sh.getLastRow()-1,Math.min(sh.getLastColumn(),10)).getValues().forEach(r=>{
    if(String(r[6]).toLowerCase()==='closed') return;
    let dates=[]; try { dates=JSON.parse(r[5]||'[]'); } catch(e) { dates=String(r[5]||'').split(','); }
    const due=dates.some(x=>{const d=reminderDate_(x),delta=d?now.getTime()-d.getTime():-1;return delta>=0&&delta<10*60*1000;});
    if(!due) return;
    const requestId=String(r[0]), already=log&&log.getLastRow()>1&&log.getRange(2,1,log.getLastRow()-1,5).getValues().some(x=>String(x[3])===requestId&&String(x[4])===bucket);
    if(already) return;
    const unit=String(r[2]);
    const explicit=String(r[10]||'').split(/[,;]+/).map(x=>x.trim()).filter(Boolean);
    const targets=explicit.length?explicit:contacts.getRange(2,1,contacts.getLastRow()-1,5).getValues().filter(c=>String(c[0])===unit&&String(c[4]).toLowerCase()==='true'&&c[2]).map(c=>String(c[2]).trim());
    targets.forEach(email=>sendMail_(email,`SCM UI reminder — ${r[11]||r[1]} for ${unit}`,`Hello SCM UI executive,\n\nA reminder to submit the ${String(r[1]).toLowerCase()} ${r[11]?'“'+r[11]+'”':''} for ${unit}.${r[4]?' Deadline: '+r[4]+'.':''}${r[3]?'\n\nReport link: '+r[3]:''}\n\nSCM UI Administration`));
    if(log) log.appendRow([now,targets.join(', '),'Scheduled request reminder',requestId,bucket]);
  });
}
function installReminderTrigger() {
  ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='sendScheduledReminders').forEach(t=>ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sendScheduledReminders').timeBased().everyMinutes(5).create();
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
