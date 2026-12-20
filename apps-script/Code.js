/** Baruch backend foundation. Deploy as a web app from SCM UI's owned account. */
const BARUCH_UNITS = ['Transport Unit','Academic Unit','Bible Study Unit','Hallelujah Choir','Deliverance Theatre Group','Library Unit','Newbreed House','Publication and Publicity Unit','Prayer Unit','Technical Unit','Ushering Unit','Evangelism Unit','School Visitation and Child Evangelism Unit','Counselling and Follow-up unit'];
const BARUCH_SHEETS = { settings:'Settings', contacts:'Contacts', requests:'Report Requests', submissions:'Submissions', committees:'Committees', links:'Report Links', log:'Notification Log' };
const BARUCH_CONFIG = {
  timezone: 'Africa/Lagos',
  weeklyDeadlineDay: 'TUESDAY', weeklyDeadlineTime: '23:59',
  weeklyReminderDays: ['THURSDAY','MONDAY'], weeklyReminderTime: '21:00'
};

function doGet(e) {
  const action = e && e.parameter && e.parameter.action;
  if (action === 'health') return json_({ok:true,service:'Baruch'});
  // Public data intentionally excluded. Authenticated admin API is a required next step.
  return json_({ok:false,error:'Admin authentication is not configured.'});
}
function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents || '{}');
    if (payload.action === 'submitReport') return json_(submitReport_(payload));
    return json_({ok:false,error:'Unknown action'});
  } catch (err) { return json_({ok:false,error:String(err)}); }
}
function submitReport_(p) {
  const props = PropertiesService.getScriptProperties();
  const spreadsheetId = props.getProperty('BARUCH_SPREADSHEET_ID');
  if (!spreadsheetId) throw new Error('BARUCH_SPREADSHEET_ID is not configured.');
  if (!p.unit || !p.email || !p.reportLink) throw new Error('Unit, email, and report link are required.');
  const ss = SpreadsheetApp.openById(spreadsheetId);
  const sheet = ss.getSheetByName(BARUCH_SHEETS.submissions) || ss.insertSheet(BARUCH_SHEETS.submissions);
  if (sheet.getLastRow() === 0) sheet.appendRow(['Timestamp','Request ID','Report type','Unit / Committee','Submitter name','Submitter email','Report link','Status']);
  const record = [new Date(),p.requestId || '',p.type || 'Weekly report',p.unit,p.name || '',p.email,p.reportLink,'Submitted'];
  sheet.appendRow(record);
  // Report links are tracked as references. Files remain in SCM UI Drive.
  const links = ss.getSheetByName(BARUCH_SHEETS.links) || ss.insertSheet(BARUCH_SHEETS.links);
  if (links.getLastRow() === 0) links.appendRow(['Timestamp','Unit / Committee','Report type','Link','Submitter email']);
  links.appendRow([new Date(),p.unit,p.type || 'Weekly report',p.reportLink,p.email]);
  return {ok:true,message:'Report recorded'};
}
function setupBaruchSheets() {
  const id = PropertiesService.getScriptProperties().getProperty('BARUCH_SPREADSHEET_ID');
  if (!id) throw new Error('Set BARUCH_SPREADSHEET_ID in Script Properties first.');
  const ss = SpreadsheetApp.openById(id);
  Object.entries(BARUCH_SHEETS).forEach(([key,name])=>{
    let sh=ss.getSheetByName(name); if(!sh) sh=ss.insertSheet(name);
    const headers={settings:['Key','Value'],contacts:['Unit','Name','Email','Phone','Active'],requests:['Request ID','Type','Unit / Committee','Report link','Deadline','Reminder schedule','Status'],submissions:['Timestamp','Request ID','Report type','Unit / Committee','Submitter name','Submitter email','Report link','Status'],committees:['Committee','Head name','Head email','Programme','Frequency','Start date','End date','Status'],links:['Timestamp','Unit / Committee','Report type','Link','Submitter email'],log:['Timestamp','Recipient','Message type','Request ID','Result']};
    if(sh.getLastRow()===0) sh.appendRow(headers[key]);
  });
  const settings=ss.getSheetByName(BARUCH_SHEETS.settings);
  if(settings.getLastRow()===1) settings.getRange(2,1,8,2).setValues([
    ['Timezone',BARUCH_CONFIG.timezone],['Weekly deadline','Tuesday 11:59 PM'],['Weekly reminders','Thursday 9:00 PM; Monday 9:00 PM'],
    ['Other requests','Admin sets deadline and reminder dates'],['Weekly form link',''],['Google Docs template ID','']
  ]);
}
/** Run daily via a time-driven trigger; messages only go to complete, active contacts. */
function sendScheduledReminders() {
  const ss=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('BARUCH_SPREADSHEET_ID'));
  const now=new Date(), day=Utilities.formatDate(now,BARUCH_CONFIG.timezone,'EEEE').toUpperCase();
  const hour=Number(Utilities.formatDate(now,BARUCH_CONFIG.timezone,'H'));
  if(hour!==21 || !BARUCH_CONFIG.weeklyReminderDays.includes(day)) return;
  const contacts=ss.getSheetByName(BARUCH_SHEETS.contacts), req=ss.getSheetByName(BARUCH_SHEETS.requests), submissions=ss.getSheetByName(BARUCH_SHEETS.submissions);
  if(!contacts || contacts.getLastRow()<2 || !req || req.getLastRow()<2) return;
  const weekly=ss.getSheetByName(BARUCH_SHEETS.settings).getRange('B5').getDisplayValue();
  const weekId=Utilities.formatDate(now,BARUCH_CONFIG.timezone,"yyyy-'W'ww");
  const sent=new Set();
  if(submissions && submissions.getLastRow()>1) submissions.getRange(2,1,submissions.getLastRow()-1,8).getValues().forEach(r=>{ if(r[1]===weekId && r[7]==='Submitted') sent.add(String(r[5]).toLowerCase()); });
  contacts.getRange(2,1,contacts.getLastRow()-1,5).getValues().forEach(r=>{
    const [unit,name,email,,active]=r; if(String(active).toLowerCase()!=='true' || !email || !/^\S+@\S+\.\S+$/.test(String(email)) || sent.has(String(email).toLowerCase())) return;
    MailApp.sendEmail(String(email),`SCM UI weekly report reminder — ${unit}`,`Hello ${name || 'Unit Head'},\n\nA gentle reminder to submit your ${unit} weekly report by Tuesday at 11:59 PM.\n\nPlease use the current reporting form in the SCM UI admin's shared reporting links.\n\nSCM UI Administration`);
    const log=ss.getSheetByName(BARUCH_SHEETS.log); log.appendRow([now,email,`Weekly reminder (${day})`,weekId,'Sent']);
  });
}
function installReminderTrigger() {
  ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='sendScheduledReminders').forEach(t=>ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sendScheduledReminders').timeBased().everyDays(1).atHour(21).inTimezone(BARUCH_CONFIG.timezone).create();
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
