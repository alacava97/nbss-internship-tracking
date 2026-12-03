const LEGACY_SPREADSHEET_ID = '1xguSZeNZD-lXfcFQosPgUqaKvT06f_XNXDQuibg5SYM';
const CENTRAL_SPREADSHEET_PROPERTY = 'CENTRAL_SPREADSHEET_ID';
const PUBLIC_WEB_APP_URL_PROPERTY = 'PUBLIC_WEB_APP_URL';
const CONFIGURED_PUBLIC_WEB_APP_URL = 'https://script.google.com/macros/s/AKfycbyTFENCCJVGTqwH4F26O6wgECkiKgecQVL-cpdgtM6q-f7NSKxSjQNi8UHhKEFY2Q_MRQ/exec';
const DEPARTMENTS_SHEET = 'Departments';
const INTERNSHIPS_SHEET = 'Internships';
const STUDENTS_SHEET = 'Students';
const APPLICATIONS_SHEET = 'Applications';

const INTERNSHIP_HEADERS = [
  'Submitted At', 'Department ID', 'Opportunity ID', 'Opportunity Provider', 'Location',
  'Start Date', 'Duration', 'Duration Unit', 'Number of Interns', 'Housing Provided',
  'Meals Provided', 'Car Requirement', 'Compensation Frequency', 'Compensation Amount (USD)',
  'Unpaid Internship', 'Overtime Available', 'Application Deadline', 'Provider Contact Name',
  'Provider Contact Email', 'Internship Description', 'Supporting Documents', 'Edit Token',
  'Edit Link', 'Publish to Students'
];
const DEPARTMENT_HEADERS = [
  'Department ID', 'Department Name', 'Active', 'Application Title', 'Submission Page Intro',
  'Student Page Title', 'Student Page Intro', 'Contact Email', 'Public Listings Enabled',
  'Show Supporting Documents to Students', 'Supporting Documents Folder ID'
];
const STUDENT_HEADERS = ['Student ID', 'Department ID', 'Email', 'First Name', 'Last Name', 'Created At', 'Updated At'];
const APPLICATION_HEADERS = ['Application ID', 'Department ID', 'Opportunity ID', 'Student ID', 'Submitted At', 'Status', 'Cover Letter', 'Resume URL', 'Administrator Notes'];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Internship Tracker')
    .addItem('Initialize / repair central database', 'initializeCentralDatabase')
    .addItem('Show department portal URLs', 'showDepartmentPortalUrls')
    .addToUi();
}

function initializeCentralDatabase() {
  const spreadsheet = SpreadsheetApp.openById(LEGACY_SPREADSHEET_ID);
  PropertiesService.getScriptProperties().setProperty(CENTRAL_SPREADSHEET_PROPERTY, spreadsheet.getId());
  ensureSheet_(spreadsheet, DEPARTMENTS_SHEET, DEPARTMENT_HEADERS);
  const internships = ensureLegacyInternshipsSheet_(spreadsheet);
  ensureHeaders_(internships, INTERNSHIP_HEADERS);
  ensureSheet_(spreadsheet, STUDENTS_SHEET, STUDENT_HEADERS);
  ensureSheet_(spreadsheet, APPLICATIONS_SHEET, APPLICATION_HEADERS);
  seedPianoDepartment_(spreadsheet);
  assignExistingRowsToPiano_(internships);
  formatDatabase_(spreadsheet);
  Logger.log('Central database initialized: ' + spreadsheet.getUrl());
  return spreadsheet.getUrl();
}

function doGet(e) {
  const params = e && e.parameter ? e.parameter : {};
  const departmentId = normalizeDepartmentId_(params.department || params.tracker || 'piano-technology');
  const department = getDepartment_(departmentId);
  if (!department || !isTrue_(department.Active)) {
    return HtmlService.createHtmlOutput('This department portal is unavailable. Please check the link with your department.');
  }
  const view = String(params.view || 'submit').toLowerCase();
  const settings = departmentSettings_(department);
  if (view === 'students') {
    if (!isTrue_(department['Public Listings Enabled'])) {
      return HtmlService.createHtmlOutput('Internship listings are not currently available.');
    }
    const template = HtmlService.createTemplateFromFile('students');
    template.settingsJson = safeJson_(settings);
    template.internshipsJson = safeJson_(getStudentInternships_(departmentId));
    template.departmentId = departmentId;
    template.trackerId = departmentId;
    return template.evaluate().setTitle(settings['Student Page Title']).addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  const token = String(params.token || '');
  const initialData = token ? getInternshipByEditToken_(departmentId, token) : null;
  if (token && !initialData) return HtmlService.createHtmlOutput('This edit link is invalid or no longer available.');
  const template = HtmlService.createTemplateFromFile('form');
  template.initialDataJson = safeJson_(initialData || {});
  template.isEditing = Boolean(initialData);
  template.trackerId = departmentId;
  template.departmentId = departmentId;
  template.settingsJson = safeJson_(settings);
  return template.evaluate().setTitle(initialData ? 'Update Internship Information' : settings['Application Title']).addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function setupCentralDatabase() {
  return initializeCentralDatabase();
}

function logDepartmentPortalUrls() {
  const base = getPublicWebAppUrl_();
  const sheet = getCentralSpreadsheet_().getSheetByName(DEPARTMENTS_SHEET);
  const rows = sheet.getDataRange().getValues();
  const headers = rows.shift();
  const idIndex = headers.indexOf('Department ID');
  const nameIndex = headers.indexOf('Department Name');
  const activeIndex = headers.indexOf('Active');
  const links = rows.filter(row => row[idIndex] && isTrue_(row[activeIndex]))
    .map(row => row[nameIndex] + '\nSubmission: ' + base + '?department=' + encodeURIComponent(row[idIndex]) +
      '\nStudent portal: ' + base + '?department=' + encodeURIComponent(row[idIndex]) + '&view=students');
  SpreadsheetApp.getUi().alert('Department portal URLs', links.join('\n\n') || 'No active departments found.', SpreadsheetApp.getUi().ButtonSet.OK);
}

function saveInternshipOpportunity(departmentId, data) {
  if (!data || typeof data !== 'object') throw new Error('No internship information was received.');
  const department = getDepartment_(normalizeDepartmentId_(departmentId));
  if (!department || !isTrue_(department.Active)) throw new Error('This department is not available.');
  const required = ['provider','contact_name','contact_email','description','location','start_date','duration','duration_unit','intern_count','application_deadline','car_requirement'];
  required.forEach(key => { if (data[key] == null || String(data[key]).trim() === '') throw new Error('Please complete all required fields.'); });
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(data.contact_email))) throw new Error('Please enter a valid contact email address.');
  if (!data.unpaid && (!data.compensation_frequency || data.compensation_amount == null || String(data.compensation_amount).trim() === '')) throw new Error('Please provide compensation details or select Unpaid internship.');

  const sheet = getCentralSpreadsheet_().getSheetByName(INTERNSHIPS_SHEET);
  const headers = ensureHeaders_(sheet, INTERNSHIP_HEADERS);
  const index = Object.fromEntries(headers.map((header, i) => [header, i]));
  const rows = sheet.getDataRange().getValues();
  const token = String(data.edit_token || '') || Utilities.getUuid();
  let rowNumber = 0;
  if (data.edit_token) {
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][index['Edit Token']]) === token && String(rows[i][index['Department ID']]) === department['Department ID']) { rowNumber = i + 1; break; }
    }
    if (!rowNumber) throw new Error('This edit link is invalid or no longer available.');
  }

  const existing = rowNumber ? String(rows[rowNumber - 1][index['Supporting Documents']] || '') : '';
  const uploads = Array.isArray(data.supporting_documents) ? data.supporting_documents : [];
  if (!rowNumber && uploads.length === 0) throw new Error('Please attach at least one supporting document.');
  const removed = new Set(Array.isArray(data.remove_supporting_documents) ? data.remove_supporting_documents.map(String) : []);
  let documents = existing.split(/\r?\n/).filter(Boolean).filter(item => !removed.has(item));
  if (uploads.length) {
    const folder = getDepartmentDocumentsFolder_(department);
    uploads.forEach(file => {
      if (!file || !file.name || !file.data) throw new Error('A supporting document could not be read.');
      const blob = Utilities.newBlob(Utilities.base64Decode(file.data), file.mimeType || 'application/octet-stream', file.name);
      documents.push((() => { const savedFile = folder.createFile(blob); return savedFile.getName() + ': ' + savedFile.getUrl(); })());
    });
  }

  const safeText = value => {
    const v = value == null ? '' : String(value).trim();
    return /^[=+@-]/.test(v) ? "'" + v : v;
  };
  const number = value => value === '' || value == null ? '' : Number(value);
  const date = value => {
    const match = String(value || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!match) throw new Error('Please enter valid dates.');
    return new Date(Number(match[1]), Number(match[2]) - 1, Number(match[3]), 12);
  };
  const opportunityId = rowNumber ? rows[rowNumber - 1][index['Opportunity ID']] : Utilities.getUuid();
  const values = {
    'Department ID': department.DepartmentId, 'Opportunity ID': opportunityId,
    'Opportunity Provider': safeText(data.provider), 'Location': safeText(data.location),
    'Start Date': date(data.start_date), 'Duration': number(data.duration), 'Duration Unit': safeText(data.duration_unit),
    'Number of Interns': number(data.intern_count), 'Housing Provided': Boolean(data.housing_provided),
    'Meals Provided': Boolean(data.meals_provided), 'Car Requirement': safeText(data.car_requirement),
    'Compensation Frequency': data.unpaid ? '' : safeText(data.compensation_frequency),
    'Compensation Amount (USD)': data.unpaid ? '' : number(data.compensation_amount),
    'Unpaid Internship': Boolean(data.unpaid), 'Overtime Available': Boolean(data.overtime_available),
    'Application Deadline': date(data.application_deadline), 'Provider Contact Name': safeText(data.contact_name),
    'Provider Contact Email': safeText(data.contact_email), 'Internship Description': safeText(data.description),
    'Supporting Documents': documents.join('\n'), 'Edit Token': token,
    'Publish to Students': rowNumber ? rows[rowNumber - 1][index['Publish to Students']] === true : false
  };
  const output = new Array(headers.length).fill('');
  if (rowNumber) output[index['Submitted At']] = rows[rowNumber - 1][index['Submitted At']];
  else output[index['Submitted At']] = new Date();
  Object.keys(values).forEach(key => output[index[key]] = values[key]);
  if (rowNumber) sheet.getRange(rowNumber, 1, 1, headers.length).setValues([output]);
  else {
    rowNumber = sheet.getLastRow() + 1;
    sheet.getRange(rowNumber, 1, 1, headers.length).setValues([output]);
  }
  const editUrl = getPublicWebAppUrl_() + '?department=' + encodeURIComponent(department.DepartmentId) + '&token=' + encodeURIComponent(token);
  sheet.getRange(rowNumber, index['Edit Link'] + 1).setValue(editUrl);
  return {success:true, message:rowNumber ? (data.edit_token ? 'Your changes have been saved.' : 'Your submission has been recorded.') : 'Your submission has been recorded.'};
}

function getStudentInternships_(departmentId) {
  const sheet = getCentralSpreadsheet_().getSheetByName(INTERNSHIPS_SHEET);
  const values = sheet.getDataRange().getValues();
  const headers = values.shift();
  const idx = Object.fromEntries(headers.map((h,i)=>[h,i]));
  const department = getDepartment_(departmentId);
  const showDocs = isTrue_(department['Show Supporting Documents to Students']);
  return values.filter(row => String(row[idx['Department ID']]) === departmentId && isTrue_(row[idx['Publish to Students']]))
    .map(row => ({
      opportunity_id:String(row[idx['Opportunity ID']] || ''), provider:String(row[idx['Opportunity Provider']] || ''),
      location:String(row[idx['Location']] || ''), start_date:formatDate_(row[idx['Start Date']]),
      duration:row[idx['Duration']] || '', duration_unit:String(row[idx['Duration Unit']] || ''),
      intern_count:row[idx['Number of Interns']] || '', housing_provided:isTrue_(row[idx['Housing Provided']]),
      meals_provided:isTrue_(row[idx['Meals Provided']]), car_requirement:String(row[idx['Car Requirement']] || ''),
      compensation_frequency:String(row[idx['Compensation Frequency']] || ''),
      compensation_amount:row[idx['Compensation Amount (USD)'] ] || '', unpaid:isTrue_(row[idx['Unpaid Internship']]),
      overtime_available:isTrue_(row[idx['Overtime Available']]), application_deadline:formatDate_(row[idx['Application Deadline']]),
      contact_name:String(row[idx['Provider Contact Name']] || ''), contact_email:String(row[idx['Provider Contact Email']] || ''),
      description:String(row[idx['Internship Description']] || ''), supporting_documents:showDocs ? String(row[idx['Supporting Documents']] || '') : ''
    }));
}

function getInternshipByEditToken_(departmentId, token) {
  const sheet = getCentralSpreadsheet_().getSheetByName(INTERNSHIPS_SHEET);
  const values = sheet.getDataRange().getValues();
  const headers = values.shift();
  const idx = Object.fromEntries(headers.map((h,i)=>[h,i]));
  const row = values.find(item => String(item[idx['Edit Token']]) === token && String(item[idx['Department ID']]) === departmentId);
  if (!row) return null;
  const get = name => row[idx[name]] == null ? '' : row[idx[name]];
  return {
    edit_token:token, provider:get('Opportunity Provider'), location:get('Location'), start_date:formatDate_(get('Start Date')),
    duration:get('Duration'), duration_unit:get('Duration Unit'), intern_count:get('Number of Interns'),
    housing_provided:isTrue_(get('Housing Provided')), meals_provided:isTrue_(get('Meals Provided')),
    car_requirement:get('Car Requirement'), compensation_frequency:get('Compensation Frequency'),
    compensation_amount:get('Compensation Amount (USD)'), unpaid:isTrue_(get('Unpaid Internship')),
    overtime_available:isTrue_(get('Overtime Available')), application_deadline:formatDate_(get('Application Deadline')),
    contact_name:get('Provider Contact Name'), contact_email:get('Provider Contact Email'),
    description:get('Internship Description'), supporting_documents:get('Supporting Documents')
  };
}

function getDepartment_(departmentId) {
  const sheet = getCentralSpreadsheet_().getSheetByName(DEPARTMENTS_SHEET);
  const values = sheet.getDataRange().getValues();
  const headers = values.shift();
  const idx = Object.fromEntries(headers.map((h,i)=>[h,i]));
  const row = values.find(item => normalizeDepartmentId_(item[idx['Department ID']]) === departmentId);
  if (!row) return null;
  const result = {};
  headers.forEach((header,i)=>result[header] = row[i]);
  return result;
}

function departmentSettings_(department) {
  const name = String(department['Department Name'] || 'Department');
  return {
    'School Name':'North Bennet Street School',
    'Department Name':name,
    'Application Title':department['Application Title'] || name + ' Internship Opportunities',
    'Submission Page Intro':department['Submission Page Intro'] || 'Provide details of an internship opportunity for ' + name + ' students.',
    'Student Page Title':department['Student Page Title'] || name + ' Internship Opportunities',
    'Student Page Intro':department['Student Page Intro'] || 'Browse internship opportunities available to students.',
    'Contact Email':department['Contact Email'] || '',
    'Public Listings Enabled':department['Public Listings Enabled'],
    'Show Supporting Documents to Students':department['Show Supporting Documents to Students']
  };
}

function getDepartmentDocumentsFolder_(department) {
  let folderId = String(department['Supporting Documents Folder ID'] || '');
  let folder = null;
  if (folderId) { try { folder = DriveApp.getFolderById(folderId); } catch (error) {} }
  if (!folder) {
    folder = DriveApp.createFolder('NBSS Internship Documents - ' + department['Department Name']);
    const sheet = getCentralSpreadsheet_().getSheetByName(DEPARTMENTS_SHEET);
    const headers = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0];
    const row = findDepartmentRow_(sheet, department['Department ID']);
    sheet.getRange(row, headers.indexOf('Supporting Documents Folder ID') + 1).setValue(folder.getId());
  }
  return folder;
}

function getCentralSpreadsheet_() {
  const id = PropertiesService.getScriptProperties().getProperty(CENTRAL_SPREADSHEET_PROPERTY);
  if (!id) throw new Error('Central database is not initialized. Run initializeCentralDatabase from the Apps Script editor first.');
  return SpreadsheetApp.openById(id);
}

function getPublicWebAppUrl_() {
  const properties = PropertiesService.getScriptProperties();
  let url = properties.getProperty(PUBLIC_WEB_APP_URL_PROPERTY) || CONFIGURED_PUBLIC_WEB_APP_URL;
  url = String(url).trim().replace(/\/$/, '');
  if (!url.startsWith('https://script.google.com/macros/s/') || !url.endsWith('/exec')) throw new Error('Set PUBLIC_WEB_APP_URL to the deployed web app URL ending in /exec.');
  if (!properties.getProperty(PUBLIC_WEB_APP_URL_PROPERTY)) properties.setProperty(PUBLIC_WEB_APP_URL_PROPERTY,url);
  return url;
}

function ensureLegacyInternshipsSheet_(spreadsheet) {
  let sheet = spreadsheet.getSheetByName(INTERNSHIPS_SHEET);
  if (!sheet) {
    sheet = spreadsheet.getSheetByName('Internship Opportunities');
    if (sheet) sheet.setName(INTERNSHIPS_SHEET);
    else sheet = spreadsheet.insertSheet(INTERNSHIPS_SHEET);
  }
  return sheet;
}

function ensureSheet_(spreadsheet, name, headers) {
  let sheet = spreadsheet.getSheetByName(name);
  if (!sheet) sheet = spreadsheet.insertSheet(name);
  ensureHeaders_(sheet,headers);
  return sheet;
}

function ensureHeaders_(sheet, requiredHeaders) {
  const width = Math.max(sheet.getLastColumn(),1);
  let headers = sheet.getRange(1,1,1,width).getValues()[0].map(v=>String(v || '').trim());
  if (!headers.some(Boolean)) headers = [];
  requiredHeaders.forEach(header => { if (!headers.includes(header)) { headers.push(header); sheet.getRange(1,headers.length).setValue(header); } });
  return headers;
}

function seedPianoDepartment_(spreadsheet) {
  const sheet = spreadsheet.getSheetByName(DEPARTMENTS_SHEET);
  const values = sheet.getDataRange().getValues();
  const idx = Object.fromEntries(values[0].map((h,i)=>[h,i]));
  if (values.slice(1).some(row => String(row[idx['Department ID']]) === 'piano-technology')) return;
  sheet.appendRow(['piano-technology','Piano Technology',true,'Piano Technology Internship Opportunities',
    'Provide details of an internship opportunity for NBSS piano technology students.',
    'Piano Technology Internship Opportunities','Browse internship opportunities available to students.','',
    true,false,'']);
}

function assignExistingRowsToPiano_(sheet) {
  const headers = ensureHeaders_(sheet,INTERNSHIP_HEADERS);
  const deptCol = headers.indexOf('Department ID') + 1;
  if (sheet.getLastRow() < 2) return;
  const range = sheet.getRange(2,deptCol,sheet.getLastRow()-1,1);
  const values = range.getValues();
  let changed = false;
  values.forEach(row => { if (!row[0]) { row[0] = 'piano-technology'; changed = true; } });
  if (changed) range.setValues(values);
}

function findDepartmentRow_(sheet, id) {
  const values = sheet.getDataRange().getValues();
  const headers = values.shift();
  const col = headers.indexOf('Department ID');
  const index = values.findIndex(row => String(row[col]) === id);
  if (index < 0) throw new Error('Department not found: ' + id);
  return index + 2;
}

function formatDatabase_(spreadsheet) {
  [DEPARTMENTS_SHEET,INTERNSHIPS_SHEET,STUDENTS_SHEET,APPLICATIONS_SHEET].forEach(name => {
    const sheet = spreadsheet.getSheetByName(name);
    sheet.setFrozenRows(1);
    sheet.getRange(1,1,1,sheet.getLastColumn()).setFontWeight('bold').setBackground('#e8efed');
    sheet.autoResizeColumns(1,Math.min(sheet.getLastColumn(),8));
  });
  const sheet = spreadsheet.getSheetByName(INTERNSHIPS_SHEET);
  const headers = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0];
  const publishCol = headers.indexOf('Publish to Students') + 1;
  if (publishCol > 0) sheet.getRange(2,publishCol,Math.max(sheet.getMaxRows()-1,1),1).insertCheckboxes();
  const departments = spreadsheet.getSheetByName(DEPARTMENTS_SHEET);
  const dh = departments.getRange(1,1,1,departments.getLastColumn()).getValues()[0];
  ['Active','Public Listings Enabled','Show Supporting Documents to Students'].forEach(key => {
    const col = dh.indexOf(key)+1;
    if (col > 0) departments.getRange(2,col,Math.max(departments.getMaxRows()-1,1),1).insertCheckboxes();
  });
}

function normalizeDepartmentId_(value) {
  return String(value || '').trim().toLowerCase().replace(/[^a-z0-9]+/g,'-').replace(/^-|-$/g,'');
}
function isTrue_(value) { return value === true || String(value).toUpperCase() === 'TRUE' || String(value).toLowerCase() === 'yes'; }
function formatDate_(value) { return value instanceof Date ? Utilities.formatDate(value,Session.getScriptTimeZone(),'yyyy-MM-dd') : ''; }
function safeJson_(value) { return JSON.stringify(value).replace(/</g,'\\u003c').replace(/>/g,'\\u003e').replace(/&/g,'\\u0026'); }
