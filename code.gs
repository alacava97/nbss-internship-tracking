const DB_PROPERTY = 'NBSS_CENTRAL_SPREADSHEET_ID';
const WEB_APP_URL_PROPERTY = 'NBSS_WEB_APP_URL';
const STUDENT_EMAIL_DOMAIN = '@nbss.edu';
const SHEETS = {
  Departments: ['Department ID','Department Name','Active','Application Title','Submission Page Intro','Student Page Title','Student Page Intro','Contact Email','Public Listings Enabled','Show Supporting Documents to Students','Supporting Documents Folder ID'],
  Internships: ['Submitted At','Department ID','Opportunity ID','Opportunity Provider','Location','Start Date','Duration','Duration Unit','Number of Interns','Housing Provided','Meals Provided','Car Requirement','Compensation Frequency','Compensation Amount (USD)','Unpaid Internship','Overtime Available','Application Deadline','Provider Contact Name','Provider Contact Email','Internship Description','Supporting Documents','Edit Token','Edit Link','Publish to Students'],
};

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Internship Tracker')
    .addItem('Initialize / repair database', 'initializeCentralDatabase')
    .addItem('Set deployed web app URL', 'setDeployedWebAppUrl')
    .addItem('Show department portal URLs', 'showDepartmentPortalUrls')
    .addToUi();
}

function initializeCentralDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Open this Apps Script project from the new central spreadsheet using Extensions → Apps Script.');
  PropertiesService.getScriptProperties().setProperty(DB_PROPERTY, ss.getId());
  ['Students','StudentDepartments','Applications','LoginCodes'].forEach(name => { const obsolete = ss.getSheetByName(name); if (obsolete) ss.deleteSheet(obsolete); });
  Object.keys(SHEETS).forEach(name => ensureSheet_(ss, name, SHEETS[name]));
  seedDepartment_(ss);
  formatDatabase_(ss);
  SpreadsheetApp.getUi().alert('Central internship database is ready in "' + ss.getName() + '".');
  return ss.getUrl();
}

function doGet(e) {
  try {
    const p = e && e.parameter ? e.parameter : {};
    const id = normalizeId_(p.department || '');
    const dept = getDepartment_(id);
    if (!dept || !truth_(dept.Active)) return HtmlService.createHtmlOutput('This department portal is unavailable. Contact the department for the correct link.');
    const settings = departmentSettings_(dept);
    if (String(p.view || '').toLowerCase() === 'students') {
      if (!truth_(dept['Public Listings Enabled'])) return HtmlService.createHtmlOutput('Student access is not currently enabled for this department.');
      const t = HtmlService.createTemplateFromFile('students');
      t.departmentId = id;
      t.settingsJson = json_(settings);
      return t.evaluate().setTitle(settings['Student Page Title']).addMetaTag('viewport','width=device-width, initial-scale=1');
    }
    const token = String(p.token || '');
    const record = token ? getOpportunityByToken_(id, token) : null;
    if (token && !record) return HtmlService.createHtmlOutput('This edit link is invalid or has expired.');
    const t = HtmlService.createTemplateFromFile('form');
    t.departmentId = id;
    t.trackerId = id;
    t.settings = settings;
    t.settingsJson = json_(settings);
    t.initialDataJson = json_(record || {});
    t.isEditing = Boolean(record);
    return t.evaluate().setTitle(record ? 'Update Internship Information' : settings['Application Title']).addMetaTag('viewport','width=device-width, initial-scale=1');
  } catch (err) {
    return HtmlService.createHtmlOutput('The internship portal could not be loaded. ' + escapeHtml_(err.message));
  }
}

function setDeployedWebAppUrl() {
  const ui = SpreadsheetApp.getUi();
  const current = PropertiesService.getScriptProperties().getProperty(WEB_APP_URL_PROPERTY) || '';
  const result = ui.prompt('Set deployed web app URL', 'Paste the full deployed URL ending in /exec. Current value: ' + (current || 'not set'), ui.ButtonSet.OK_CANCEL);
  if (result.getSelectedButton() !== ui.Button.OK) return;
  const url = String(result.getResponseText() || '').trim();
  if (!/^https:\/\/script\.google\.com\/macros\/s\/[^/]+\/exec$/.test(url)) {
    ui.alert('Invalid URL. Paste the deployed Apps Script web app URL ending in /exec.');
    return;
  }
  PropertiesService.getScriptProperties().setProperty(WEB_APP_URL_PROPERTY, url);
  ui.alert('Web app URL saved. Department portal links can now be generated.');
}

function webAppUrl_() {
  // Prefer the URL explicitly saved by the spreadsheet owner. Apps Script may
  // return a domain-specific /a/<domain>/ URL that does not open reliably.
  const saved = PropertiesService.getScriptProperties().getProperty(WEB_APP_URL_PROPERTY);
  if (saved) return canonicalWebAppUrl_(saved);

  // Fallback for deployments where the owner has not saved the URL yet.
  const deployed = ScriptApp.getService().getUrl();
  if (deployed) return canonicalWebAppUrl_(deployed);

  throw new Error('The deployed web app URL is not set. Deploy the project as a web app, then choose Internship Tracker → Set deployed web app URL and paste the URL ending in /exec.');
}

function canonicalWebAppUrl_(value) {
  const url = String(value || '').trim();
  // Accept both the standard Apps Script URL and Google's domain-specific
  // variant, but always emit the standard URL form.
  const match = url.match(/^https:\/\/script\.google\.com\/(?:a\/[^/]+\/)?macros\/s\/([^/?#]+)\/exec\/?(?:[?#].*)?$/);
  if (!match) throw new Error('The saved web app URL is invalid. Use the deployed URL ending in /exec.');
  return 'https://script.google.com/macros/s/' + match[1] + '/exec';
}

function portalUrl_(departmentId, params) {
  const query = Object.keys(params || {}).map(key =>
    encodeURIComponent(key) + '=' + encodeURIComponent(String(params[key]))
  );
  query.unshift('department=' + encodeURIComponent(normalizeId_(departmentId)));
  return webAppUrl_() + '?' + query.join('&');
}

function showDepartmentPortalUrls() {
  const ui = SpreadsheetApp.getUi();
  let base;
  try { base = webAppUrl_(); } catch (err) { ui.alert(err.message); return; }
  const rows = getRows_('Departments');
  const links = rows.filter(r => truth_(r.Active)).map(r => {
    const id = normalizeId_(r['Department ID']);
    return r['Department Name'] + '\nSubmission: ' + portalUrl_(id, {}) +
      '\nStudent portal: ' + portalUrl_(id, {view:'students'});
  });
  SpreadsheetApp.getUi().alert('Department portal URLs', links.join('\n\n') || 'No active departments.', SpreadsheetApp.getUi().ButtonSet.OK);
}

function saveInternshipOpportunity(departmentId, data) {
  const dept = requireDepartment_(departmentId);
  if (!data || typeof data !== 'object') throw new Error('No internship information was received.');
  ['provider','contact_name','contact_email','description','location','start_date','duration','duration_unit','intern_count','application_deadline','car_requirement'].forEach(k => {
    if (data[k] == null || String(data[k]).trim() === '') throw new Error('Please complete all required fields.');
  });
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(data.contact_email))) throw new Error('Enter a valid contact email.');
  if (!data.unpaid && (!data.compensation_frequency || data.compensation_amount === '' || data.compensation_amount == null)) throw new Error('Enter compensation details or select Unpaid internship.');
  const sh = db_().getSheetByName('Internships');
  const headers = headers_(sh);
  const rows = sh.getDataRange().getValues();
  const ix = Object.fromEntries(headers.map((h,i)=>[h,i]));
  const token = String(data.edit_token || '') || Utilities.getUuid();
  let rowNo = 0;
  if (data.edit_token) {
    for (let i=1;i<rows.length;i++) if (String(rows[i][ix['Edit Token']])===token && String(rows[i][ix['Department ID']])===normalizeId_(departmentId)) { rowNo=i+1; break; }
    if (!rowNo) throw new Error('This edit link is invalid or has expired.');
  }
  const old = rowNo ? rows[rowNo-1] : [];
  const priorDocs = String(old[ix['Supporting Documents']] || '').split(/\r?\n/).filter(Boolean);
  const removed = new Set((data.remove_supporting_documents || []).map(String));
  const docs = priorDocs.filter(x=>!removed.has(x));
  const uploads = Array.isArray(data.supporting_documents) ? data.supporting_documents : [];
  if (!rowNo && !uploads.length) throw new Error('Attach at least one supporting document.');
  uploads.forEach(f => {
    if (!f || !f.name || !f.data) throw new Error('A supporting document could not be read.');
    const folder = departmentFolder_(dept);
    const blob = Utilities.newBlob(Utilities.base64Decode(f.data), f.mimeType || 'application/octet-stream', f.name);
    const file = folder.createFile(blob);
    docs.push(file.getName() + ': ' + file.getUrl());
  });
  const val = v => safeCell_(v);
  const date = v => {
    const m=String(v||'').match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if(!m) throw new Error('Enter valid dates.');
    return new Date(+m[1],+m[2]-1,+m[3],12);
  };
  const record = {
    'Submitted At': rowNo ? old[ix['Submitted At']] : new Date(),
    'Department ID': normalizeId_(departmentId),
    'Opportunity ID': rowNo ? old[ix['Opportunity ID']] : Utilities.getUuid(),
    'Opportunity Provider': val(data.provider), 'Location': val(data.location),
    'Start Date': date(data.start_date), 'Duration': Number(data.duration), 'Duration Unit': val(data.duration_unit),
    'Number of Interns': Number(data.intern_count), 'Housing Provided': Boolean(data.housing_provided),
    'Meals Provided': Boolean(data.meals_provided), 'Car Requirement': val(data.car_requirement),
    'Compensation Frequency': data.unpaid ? '' : val(data.compensation_frequency),
    'Compensation Amount (USD)': data.unpaid ? '' : Number(data.compensation_amount),
    'Unpaid Internship': Boolean(data.unpaid), 'Overtime Available': Boolean(data.overtime_available),
    'Application Deadline': date(data.application_deadline), 'Provider Contact Name': val(data.contact_name),
    'Provider Contact Email': val(data.contact_email), 'Internship Description': val(data.description),
    'Supporting Documents': docs.join('\n'), 'Edit Token': token,
    'Publish to Students': rowNo ? truth_(old[ix['Publish to Students']]) : false
  };
  const output = headers.map(h => Object.prototype.hasOwnProperty.call(record,h) ? record[h] : (h==='Edit Link' ? '' : (rowNo ? old[ix[h]] : '')));
  if (rowNo) sh.getRange(rowNo,1,1,headers.length).setValues([output]);
  else { rowNo=sh.getLastRow()+1; sh.getRange(rowNo,1,1,headers.length).setValues([output]); }
  const link = portalUrl_(departmentId, {token:token});
  sh.getRange(rowNo,ix['Edit Link']+1).setValue(link);
  return {success:true,message:data.edit_token ? 'Your changes have been saved.' : 'Your submission has been recorded.'};
}

function getStudentOpportunities(departmentId, email) {
  const dept = requireDepartment_(departmentId);
  if (!truth_(dept['Public Listings Enabled'])) throw new Error('Student access is not enabled.');
  email = normalizeEmail_(email);
  if (!validEmail_(email) || !email.endsWith(STUDENT_EMAIL_DOMAIN)) {
    throw new Error('Enter an email address ending in ' + STUDENT_EMAIL_DOMAIN + '.');
  }
  const showDocuments = truth_(dept['Show Supporting Documents to Students']);
  const opportunities = getRows_('Internships')
    .filter(r => normalizeId_(r['Department ID']) === normalizeId_(departmentId) && truth_(r['Publish to Students']))
    .map(r => ({
      id: String(r['Opportunity ID']),
      provider: String(r['Opportunity Provider'] || ''),
      location: String(r['Location'] || ''),
      startDate: formatDate_(r['Start Date']),
      duration: r['Duration'] || '',
      durationUnit: String(r['Duration Unit'] || ''),
      internCount: r['Number of Interns'] || '',
      housing: truth_(r['Housing Provided']),
      meals: truth_(r['Meals Provided']),
      car: String(r['Car Requirement'] || ''),
      compensation: truth_(r['Unpaid Internship']) ? 'Unpaid' : (r['Compensation Amount (USD)'] ? '

function getOpportunityByToken_(departmentId, token) {
  const row=getRows_('Internships').find(r=>String(r['Edit Token'])===token && normalizeId_(r['Department ID'])===departmentId);
  if(!row)return null;
  return {edit_token:token,provider:row['Opportunity Provider'],location:row.Location,start_date:formatDate_(row['Start Date']),duration:row.Duration,duration_unit:row['Duration Unit'],intern_count:row['Number of Interns'],housing_provided:truth_(row['Housing Provided']),meals_provided:truth_(row['Meals Provided']),car_requirement:row['Car Requirement'],compensation_frequency:row['Compensation Frequency'],compensation_amount:row['Compensation Amount (USD)'],unpaid:truth_(row['Unpaid Internship']),overtime_available:truth_(row['Overtime Available']),application_deadline:formatDate_(row['Application Deadline']),contact_name:row['Provider Contact Name'],contact_email:row['Provider Contact Email'],description:row['Internship Description'],supporting_documents:row['Supporting Documents']};
}
function getDepartment_(id){return getRows_('Departments').find(r=>normalizeId_(r['Department ID'])===normalizeId_(id))||null;}
function requireDepartment_(id){const d=getDepartment_(id);if(!d||!truth_(d.Active))throw new Error('This department portal is unavailable.');return d;}
function departmentSettings_(d){const n=String(d['Department Name']||'Department');return {'School Name':'North Bennet Street School','Department Name':n,'Application Title':d['Application Title']||n+' Internship Opportunities','Submission Page Intro':d['Submission Page Intro']||'Submit an internship opportunity for this department.','Student Page Title':d['Student Page Title']||n+' Internship Opportunities','Student Page Intro':d['Student Page Intro']||'Sign in with your email to browse opportunities and manage your applications.','Contact Email':d['Contact Email']||''};}
function departmentFolder_(d){let id=String(d['Supporting Documents Folder ID']||'');if(id)return DriveApp.getFolderById(id);const folder=DriveApp.createFolder('NBSS Internship Documents - '+d['Department Name']);const sh=db_().getSheetByName('Departments');const rows=sh.getDataRange().getValues();const ix=rows[0].indexOf('Department ID'),fx=rows[0].indexOf('Supporting Documents Folder ID');for(let i=1;i<rows.length;i++)if(normalizeId_(rows[i][ix])===normalizeId_(d['Department ID'])){sh.getRange(i+1,fx+1).setValue(folder.getId());break;}return folder;}
function db_(){const id=PropertiesService.getScriptProperties().getProperty(DB_PROPERTY);if(!id)throw new Error('The database is not initialized. Open the bound spreadsheet and run initializeCentralDatabase.');return SpreadsheetApp.openById(id);}
function getRows_(name){const sh=db_().getSheetByName(name);if(!sh)throw new Error('Missing database tab: '+name);const values=sh.getDataRange().getValues();if(values.length<2)return [];const h=values[0];return values.slice(1).filter(r=>r.some(v=>v!==''&&v!==null)).map(r=>Object.fromEntries(h.map((x,i)=>[x,r[i]])));}
function ensureSheet_(ss,name,headers){let sh=ss.getSheetByName(name);if(!sh)sh=ss.insertSheet(name);const existing=sh.getLastColumn()?sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0]:[];headers.forEach(h=>{if(!existing.includes(h)){sh.getRange(1,sh.getLastColumn()+1).setValue(h);existing.push(h);}});if(sh.getLastRow()===0)sh.getRange(1,1,1,headers.length).setValues([headers]);sh.setFrozenRows(1);return sh;}
function headers_(sh){return sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];}
function seedDepartment_(ss){const sh=ss.getSheetByName('Departments');if(sh.getLastRow()>1)return;sh.appendRow(['piano-technology','Piano Technology',true,'Piano Technology Internship Opportunity','Submit an internship opportunity for Piano Technology students.','Piano Technology Internship Opportunities','Sign in with your email to browse opportunities and manage applications.','',true,false,'']);}
function formatDatabase_(ss){Object.keys(SHEETS).forEach(n=>{const sh=ss.getSheetByName(n);sh.setFrozenRows(1);sh.getRange(1,1,1,sh.getLastColumn()).setFontWeight('bold').setWrap(true);sh.autoResizeColumns(1,Math.min(sh.getLastColumn(),12));});}
function normalizeId_(v){return String(v||'').trim().toLowerCase().replace(/[^a-z0-9-]+/g,'-').replace(/^-+|-+$/g,'');}
function normalizeEmail_(v){return String(v||'').trim().toLowerCase();}
function validEmail_(v){return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v);}
function truth_(v){return v===true||String(v).toLowerCase()==='true'||String(v).toLowerCase()==='yes'||String(v)==='1';}
function safeCell_(v){const s=String(v==null?'':v).trim();return /^[=+@-]/.test(s)?"'"+s:s;}
function json_(v){return JSON.stringify(v).replace(/</g,'\\u003c').replace(/>/g,'\\u003e').replace(/&/g,'\\u0026');}
function formatDate_(v){if(!v)return '';const d=v instanceof Date?v:new Date(v);return isNaN(d.getTime())?'':Utilities.formatDate(d,Session.getScriptTimeZone(),'yyyy-MM-dd');}
function escapeHtml_(s){return String(s||'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));}
 + Number(r['Compensation Amount (USD)']).toLocaleString() + ' ' + String(r['Compensation Frequency'] || '') : 'Not specified'),
      overtime: truth_(r['Overtime Available']),
      deadline: formatDate_(r['Application Deadline']),
      description: String(r['Internship Description'] || ''),
      contactName: String(r['Provider Contact Name'] || ''),
      contactEmail: String(r['Provider Contact Email'] || ''),
      documents: showDocuments ? String(r['Supporting Documents'] || '') : ''
    }));
  return {opportunities: opportunities};
}

function getOpportunityByToken_(departmentId, token) {
  const row=getRows_('Internships').find(r=>String(r['Edit Token'])===token && normalizeId_(r['Department ID'])===departmentId);
  if(!row)return null;
  return {edit_token:token,provider:row['Opportunity Provider'],location:row.Location,start_date:formatDate_(row['Start Date']),duration:row.Duration,duration_unit:row['Duration Unit'],intern_count:row['Number of Interns'],housing_provided:truth_(row['Housing Provided']),meals_provided:truth_(row['Meals Provided']),car_requirement:row['Car Requirement'],compensation_frequency:row['Compensation Frequency'],compensation_amount:row['Compensation Amount (USD)'],unpaid:truth_(row['Unpaid Internship']),overtime_available:truth_(row['Overtime Available']),application_deadline:formatDate_(row['Application Deadline']),contact_name:row['Provider Contact Name'],contact_email:row['Provider Contact Email'],description:row['Internship Description'],supporting_documents:row['Supporting Documents']};
}
function getDepartment_(id){return getRows_('Departments').find(r=>normalizeId_(r['Department ID'])===normalizeId_(id))||null;}
function requireDepartment_(id){const d=getDepartment_(id);if(!d||!truth_(d.Active))throw new Error('This department portal is unavailable.');return d;}
function departmentSettings_(d){const n=String(d['Department Name']||'Department');return {'School Name':'North Bennet Street School','Department Name':n,'Application Title':d['Application Title']||n+' Internship Opportunities','Submission Page Intro':d['Submission Page Intro']||'Submit an internship opportunity for this department.','Student Page Title':d['Student Page Title']||n+' Internship Opportunities','Student Page Intro':d['Student Page Intro']||'Sign in with your email to browse opportunities and manage your applications.','Contact Email':d['Contact Email']||''};}
function departmentFolder_(d){let id=String(d['Supporting Documents Folder ID']||'');if(id)return DriveApp.getFolderById(id);const folder=DriveApp.createFolder('NBSS Internship Documents - '+d['Department Name']);const sh=db_().getSheetByName('Departments');const rows=sh.getDataRange().getValues();const ix=rows[0].indexOf('Department ID'),fx=rows[0].indexOf('Supporting Documents Folder ID');for(let i=1;i<rows.length;i++)if(normalizeId_(rows[i][ix])===normalizeId_(d['Department ID'])){sh.getRange(i+1,fx+1).setValue(folder.getId());break;}return folder;}
function studentSession_(token){const raw=CacheService.getScriptCache().get('student_session_'+String(token||''));if(!raw)throw new Error('Your session has expired. Request a new sign-in code.');return JSON.parse(raw);}
function db_(){const id=PropertiesService.getScriptProperties().getProperty(DB_PROPERTY);if(!id)throw new Error('The database is not initialized. Open the bound spreadsheet and run initializeCentralDatabase.');return SpreadsheetApp.openById(id);}
function getRows_(name){const sh=db_().getSheetByName(name);if(!sh)throw new Error('Missing database tab: '+name);const values=sh.getDataRange().getValues();if(values.length<2)return [];const h=values[0];return values.slice(1).filter(r=>r.some(v=>v!==''&&v!==null)).map(r=>Object.fromEntries(h.map((x,i)=>[x,r[i]])));}
function ensureSheet_(ss,name,headers){let sh=ss.getSheetByName(name);if(!sh)sh=ss.insertSheet(name);const existing=sh.getLastColumn()?sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0]:[];headers.forEach(h=>{if(!existing.includes(h)){sh.getRange(1,sh.getLastColumn()+1).setValue(h);existing.push(h);}});if(sh.getLastRow()===0)sh.getRange(1,1,1,headers.length).setValues([headers]);sh.setFrozenRows(1);return sh;}
function headers_(sh){return sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];}
function seedDepartment_(ss){const sh=ss.getSheetByName('Departments');if(sh.getLastRow()>1)return;sh.appendRow(['piano-technology','Piano Technology',true,'Piano Technology Internship Opportunity','Submit an internship opportunity for Piano Technology students.','Piano Technology Internship Opportunities','Sign in with your email to browse opportunities and manage applications.','',true,false,'']);}
function formatDatabase_(ss){Object.keys(SHEETS).forEach(n=>{const sh=ss.getSheetByName(n);sh.setFrozenRows(1);sh.getRange(1,1,1,sh.getLastColumn()).setFontWeight('bold').setWrap(true);sh.autoResizeColumns(1,Math.min(sh.getLastColumn(),12));});}
function normalizeId_(v){return String(v||'').trim().toLowerCase().replace(/[^a-z0-9-]+/g,'-').replace(/^-+|-+$/g,'');}
function normalizeEmail_(v){return String(v||'').trim().toLowerCase();}
function validEmail_(v){return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v);}
function truth_(v){return v===true||String(v).toLowerCase()==='true'||String(v).toLowerCase()==='yes'||String(v)==='1';}
function safeCell_(v){const s=String(v==null?'':v).trim();return /^[=+@-]/.test(s)?"'"+s:s;}
function digest_(s){return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,s));}
function json_(v){return JSON.stringify(v).replace(/</g,'\\u003c').replace(/>/g,'\\u003e').replace(/&/g,'\\u0026');}
function formatDate_(v){if(!v)return '';const d=v instanceof Date?v:new Date(v);return isNaN(d.getTime())?'':Utilities.formatDate(d,Session.getScriptTimeZone(),'yyyy-MM-dd');}
function escapeHtml_(s){return String(s||'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));}
