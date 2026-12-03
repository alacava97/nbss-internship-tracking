const LEGACY_SPREADSHEET_ID = '1xguSZeNZD-lXfcFQosPgUqaKvT06f_XNXDQuibg5SYM';
const SHEET_NAME = 'Internships';
const SETTINGS_SHEET_NAME = 'Settings';
const DEFAULT_TRACKER_PROPERTY = 'DEFAULT_TRACKER_ID';
const PUBLIC_WEB_APP_URL_PROPERTY = 'PUBLIC_WEB_APP_URL';
const CONFIGURED_PUBLIC_WEB_APP_URL = 'https://script.google.com/macros/s/AKfycbyTFENCCJVGTqwH4F26O6wgECkiKgecQVL-cpdgtM6q-f7NSKxSjQNi8UHhKEFY2Q_MRQ/exec';

const DATA_HEADERS = [
  'Submitted At', 'Opportunity Provider', 'Location', 'Start Date', 'Duration',
  'Duration Unit', 'Number of Interns', 'Housing Provided', 'Meals Provided',
  'Car Requirement', 'Compensation Frequency', 'Compensation Amount (USD)',
  'Unpaid Internship', 'Overtime Available', 'Application Deadline',
  'Provider Contact Name', 'Provider Contact Email', 'Internship Description',
  'Supporting Documents', 'Edit Token', 'Edit Link', 'Publish to Students'
];

const DEFAULT_SETTINGS = [
  ['Department Name', 'Piano Technology'],
  ['School Name', 'North Bennet Street School'],
  ['Application Title', 'Piano Technology Internship Opportunities'],
  ['Submission Page Intro', 'Provide details of an internship opportunity for NBSS piano technology students.'],
  ['Student Page Title', 'Piano Technology Internship Opportunities'],
  ['Student Page Intro', 'Browse internship opportunities available to students.'],
  ['Contact Email', ''],
  ['Public Listings Enabled', true],
  ['Show Supporting Documents to Students', false],
  ['Supporting Documents Folder ID', '']
];

function onOpen() {
  SpreadsheetApp.getUi()
    .createAddonMenu()
    .addItem('Create a new tracker spreadsheet', 'createNewTrackerSpreadsheet')
    .addItem('Initialize this spreadsheet', 'initializeTracker')
    .addSeparator()
    .addItem('Create edit link for selected row', 'createEditLinkForSelectedRow')
    .addItem('Show submission page link', 'showSubmissionPageLink')
    .addItem('Show student listings link', 'showStudentListingsLink')
    .addToUi();
}

function onInstall() {
  onOpen();
}


function createNewTrackerSpreadsheet() {
  const appOwner = PropertiesService.getScriptProperties().getProperty('CENTRAL_APP_OWNER_EMAIL');
  if (!appOwner) throw new Error('The add-on has not been configured. The application owner must set CENTRAL_APP_OWNER_EMAIL in the Apps Script project properties before trackers can be initialized.');

  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt(
    'Create Internship Tracker',
    'Enter the department or program name:',
    ui.ButtonSet.OK_CANCEL
  );
  if (response.getSelectedButton() !== ui.Button.OK) return;
  const department = response.getResponseText().trim();
  if (!department) throw new Error('A department or program name is required.');

  const spreadsheet = SpreadsheetApp.create(department + ' Internship Tracker');
  initializeTrackerSpreadsheet_(spreadsheet, department, appOwner);
  ui.alert(
    'Tracker created',
    'Your independent internship tracker is ready. Open the spreadsheet to edit its Settings tab.\n\nSpreadsheet: ' + spreadsheet.getUrl(),
    ui.ButtonSet.OK
  );
}

function initializeTrackerSpreadsheet_(spreadsheet, department, appOwner) {
  const settings = ensureSettingsSheet_(spreadsheet);
  setSetting_(settings, 'Department Name', department);
  setSetting_(settings, 'School Name', 'North Bennet Street School');
  setSetting_(settings, 'Application Title', department + ' Internship Opportunities');
  setSetting_(settings, 'Submission Page Intro', 'Provide details of an internship opportunity for ' + department + ' students.');
  setSetting_(settings, 'Student Page Title', department + ' Internship Opportunities');
  setSetting_(settings, 'Student Page Intro', 'Browse internship opportunities available to ' + department + ' students.');

  const sheet = ensureInternshipsSheet_(spreadsheet);
  ensureDataColumns_(sheet);
  if (appOwner.toLowerCase() !== Session.getEffectiveUser().getEmail().toLowerCase()) {
    spreadsheet.addEditor(appOwner);
  }

  const trackerId = Utilities.getUuid().replace(/-/g, '');
  registerTracker_(trackerId, spreadsheet.getId());
  return trackerId;
}

function initializeTracker() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  if (!spreadsheet) throw new Error('Open the spreadsheet you want to use as an internship tracker.');

  const appOwner = PropertiesService.getScriptProperties().getProperty('CENTRAL_APP_OWNER_EMAIL');
  if (!appOwner) throw new Error('The add-on has not been configured. The application owner must set CENTRAL_APP_OWNER_EMAIL in the Apps Script project properties before trackers can be initialized.');

  const ui = SpreadsheetApp.getUi();
  const existingId = getTrackerIdForSpreadsheet_(spreadsheet.getId());
  if (existingId) {
    ui.alert('This spreadsheet is already initialized. Tracker ID: ' + existingId);
    return;
  }

  const response = ui.prompt(
    'Initialize Internship Tracker',
    'Enter the department or program name:',
    ui.ButtonSet.OK_CANCEL
  );
  if (response.getSelectedButton() !== ui.Button.OK) return;
  const department = response.getResponseText().trim();
  if (!department) throw new Error('A department or program name is required.');

  const trackerId = initializeTrackerSpreadsheet_(spreadsheet, department, appOwner);

  ui.alert(
    'Tracker initialized',
    'Your spreadsheet is ready. Add a Contact Email in Settings, then use the menu to retrieve the submission and student listing links.\n\nTracker ID: ' + trackerId,
    ui.ButtonSet.OK
  );
}

function migrateLegacyTracker() {
  const spreadsheet = SpreadsheetApp.openById(LEGACY_SPREADSHEET_ID);
  ensureSettingsSheet_(spreadsheet);
  const sheet = ensureInternshipsSheet_(spreadsheet);
  ensureDataColumns_(sheet);
  const existingId = getTrackerIdForSpreadsheet_(spreadsheet.getId());
  const trackerId = existingId || Utilities.getUuid().replace(/-/g, '');
  registerTracker_(trackerId, spreadsheet.getId());
  PropertiesService.getScriptProperties().setProperty(DEFAULT_TRACKER_PROPERTY, trackerId);
  Logger.log('Legacy tracker registered. Tracker ID: ' + trackerId);
}

function doGet(e) {
  const params = e && e.parameter ? e.parameter : {};
  const trackerId = String(params.tracker || PropertiesService.getScriptProperties().getProperty(DEFAULT_TRACKER_PROPERTY) || '');
  if (!trackerId) return HtmlService.createHtmlOutput('This internship tracker link is missing its tracker identifier.');
  const tracker = getTracker_(trackerId);
  if (!tracker) return HtmlService.createHtmlOutput('This internship tracker could not be found or is no longer available.');

  const settings = getSettings_(tracker.spreadsheetId);
  const view = String(params.view || 'submit').toLowerCase();

  if (view === 'students') {
    if (!isSettingTrue_(settings['Public Listings Enabled'])) {
      return HtmlService.createHtmlOutput('Internship listings are not currently available.');
    }
    const template = HtmlService.createTemplateFromFile('students');
    template.settingsJson = safeJson_(settings);
    template.internshipsJson = safeJson_(getStudentInternships_(tracker.spreadsheetId));
    template.trackerId = trackerId;
    return template.evaluate()
      .setTitle(settings['Student Page Title'] || settings['Application Title'] || 'Internship Opportunities')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }

  const token = String(params.token || '');
  const initialData = token ? getInternshipByEditToken_(tracker.spreadsheetId, token) : null;
  if (token && !initialData) {
    return HtmlService.createHtmlOutput('This edit link is invalid or no longer available.');
  }
  const template = HtmlService.createTemplateFromFile('form');
  template.initialDataJson = safeJson_(initialData || {});
  template.isEditing = Boolean(initialData);
  template.trackerId = trackerId;
  template.settingsJson = safeJson_(settings);
  return template.evaluate()
    .setTitle(initialData ? 'Update Internship Information' : (settings['Application Title'] || 'Internship Opportunities'))
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getPublicWebAppUrl_() {
  const properties = PropertiesService.getScriptProperties();
  let url = properties.getProperty(PUBLIC_WEB_APP_URL_PROPERTY);

  // Seed the Script Property with the confirmed deployment URL if it has not been configured yet.
  if (!url) {
    url = CONFIGURED_PUBLIC_WEB_APP_URL;
    properties.setProperty(PUBLIC_WEB_APP_URL_PROPERTY, url);
  }

  url = String(url).trim();
  if (url.endsWith('/')) url = url.slice(0, -1);
  if (!url.startsWith('https://script.google.com/macros/s/') || !url.endsWith('/exec')) {
    throw new Error('The PUBLIC_WEB_APP_URL script property must contain the deployed web app URL ending in /exec.');
  }
  return url;
}

function authorizeDriveAccess() {
  DriveApp.getRootFolder().getName();
}

function showSubmissionPageLink() {
  const trackerId = requireCurrentTrackerId_();
  const url = getPublicWebAppUrl_() + '?tracker=' + encodeURIComponent(trackerId);
  SpreadsheetApp.getUi().alert('Submission page', url, SpreadsheetApp.getUi().ButtonSet.OK);
}

function showStudentListingsLink() {
  const trackerId = requireCurrentTrackerId_();
  const url = getPublicWebAppUrl_() + '?tracker=' + encodeURIComponent(trackerId) + '&view=students';
  SpreadsheetApp.getUi().alert('Student listings page', url, SpreadsheetApp.getUi().ButtonSet.OK);
}

function createEditLinkForSelectedRow() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getActiveSheet();
  if (!sheet || sheet.getName() !== SHEET_NAME) throw new Error('Select a row on the Internships sheet.');
  const rowNumber = sheet.getActiveRange().getRow();
  if (rowNumber < 2) throw new Error('Select an internship entry, not the header row.');

  const trackerId = requireCurrentTrackerId_();
  const headers = ensureDataColumns_(sheet);
  const tokenColumn = headers.indexOf('Edit Token') + 1;
  const linkColumn = headers.indexOf('Edit Link') + 1;
  let token = String(sheet.getRange(rowNumber, tokenColumn).getValue() || '');
  if (!token) {
    token = Utilities.getUuid();
    sheet.getRange(rowNumber, tokenColumn).setValue(token);
  }
  const url = getPublicWebAppUrl_() + '?tracker=' + encodeURIComponent(trackerId) + '&token=' + encodeURIComponent(token);
  sheet.getRange(rowNumber, linkColumn).setValue(url);
  SpreadsheetApp.getUi().alert('Edit link created', url, SpreadsheetApp.getUi().ButtonSet.OK);
}

function saveInternshipOpportunity(trackerId, data) {
  if (!data || typeof data !== 'object') throw new Error('No internship information was received.');
  const tracker = getTracker_(String(trackerId || ''));
  if (!tracker) throw new Error('This internship tracker is invalid or unavailable.');

  const requiredFields = [
    'provider', 'contact_name', 'contact_email', 'description', 'location',
    'start_date', 'duration', 'duration_unit', 'intern_count',
    'application_deadline', 'car_requirement'
  ];
  for (const field of requiredFields) {
    if (data[field] == null || String(data[field]).trim() === '') {
      throw new Error('Please complete all required fields.');
    }
  }
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(data.contact_email))) {
    throw new Error('Please enter a valid contact email address.');
  }
  if (!data.unpaid && (!data.compensation_frequency ||
      data.compensation_amount == null || String(data.compensation_amount).trim() === '')) {
    throw new Error('Please provide compensation details or select Unpaid internship.');
  }

  const spreadsheet = SpreadsheetApp.openById(tracker.spreadsheetId);
  const sheet = ensureInternshipsSheet_(spreadsheet);
  const headers = ensureDataColumns_(sheet);
  const headerMap = Object.fromEntries(headers.map((header, index) => [header, index + 1]));

  const textValue = value => {
    const text = value == null ? '' : String(value).trim();
    return /^[=+@-]/.test(text) ? "'" + text : text;
  };
  const numberValue = value => {
    if (value == null || value === '') return '';
    const number = Number(value);
    if (!Number.isFinite(number) || number < 0) throw new Error('Please enter valid non-negative numbers.');
    return number;
  };
  const dateValue = value => {
    if (!value) return '';
    const match = String(value).match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!match) throw new Error('Please enter valid dates.');
    return new Date(Number(match[1]), Number(match[2]) - 1, Number(match[3]), 12);
  };

  let rowNumber = 0;
  let token = String(data.edit_token || '');
  if (token) {
    const tokenColumn = headerMap['Edit Token'];
    const rowCount = Math.max(sheet.getLastRow() - 1, 1);
    const tokenValues = sheet.getRange(2, tokenColumn, rowCount, 1).getValues().flat().map(String);
    const foundIndex = tokenValues.indexOf(token);
    if (foundIndex < 0) throw new Error('This edit link is invalid or no longer available.');
    rowNumber = foundIndex + 2;
  }

  const existingDocuments = rowNumber
    ? String(sheet.getRange(rowNumber, headerMap['Supporting Documents']).getValue() || '')
    : '';
  const uploadedDocuments = Array.isArray(data.supporting_documents) ? data.supporting_documents : [];
  if (!rowNumber && uploadedDocuments.length === 0) {
    throw new Error('Please attach at least one supporting document.');
  }

  const documentsToRemove = new Set(
    Array.isArray(data.remove_supporting_documents) ? data.remove_supporting_documents.map(String) : []
  );
  const retainedDocuments = existingDocuments
    ? existingDocuments.split(/\r?\n/).filter(entry => entry && !documentsToRemove.has(entry))
    : [];
  let documentLinks = retainedDocuments.join('\n');

  if (uploadedDocuments.length) {
    const folder = getSupportingDocumentsFolder_(tracker.spreadsheetId);
    const newLinks = uploadedDocuments.map(document => {
      if (!document || !document.name || !document.data) throw new Error('One of the supporting documents could not be read.');
      const bytes = Utilities.base64Decode(document.data);
      const blob = Utilities.newBlob(bytes, document.mimeType || 'application/octet-stream', document.name);
      const file = folder.createFile(blob);
      return file.getName() + ': ' + file.getUrl();
    });
    documentLinks = [documentLinks, newLinks.join('\n')].filter(Boolean).join('\n');
  }

  if (!token) token = Utilities.getUuid();
  const publishValue = rowNumber
    ? sheet.getRange(rowNumber, headerMap['Publish to Students']).getValue() !== false
    : false;
  const values = {
    'Opportunity Provider': textValue(data.provider),
    'Location': textValue(data.location),
    'Start Date': dateValue(data.start_date),
    'Duration': numberValue(data.duration),
    'Duration Unit': textValue(data.duration_unit),
    'Number of Interns': numberValue(data.intern_count),
    'Housing Provided': Boolean(data.housing_provided),
    'Meals Provided': Boolean(data.meals_provided),
    'Car Requirement': textValue(data.car_requirement),
    'Compensation Frequency': data.unpaid ? '' : textValue(data.compensation_frequency),
    'Compensation Amount (USD)': data.unpaid ? '' : numberValue(data.compensation_amount),
    'Unpaid Internship': Boolean(data.unpaid),
    'Overtime Available': Boolean(data.overtime_available),
    'Application Deadline': dateValue(data.application_deadline),
    'Provider Contact Name': textValue(data.contact_name),
    'Provider Contact Email': textValue(data.contact_email),
    'Internship Description': textValue(data.description),
    'Supporting Documents': documentLinks,
    'Edit Token': token,
    'Publish to Students': publishValue
  };

  if (rowNumber) {
    Object.entries(values).forEach(([header, value]) => sheet.getRange(rowNumber, headerMap[header]).setValue(value));
    return { success: true, message: 'Your changes have been saved.' };
  }

  const newRow = new Array(headers.length).fill('');
  newRow[headerMap['Submitted At'] - 1] = new Date();
  Object.entries(values).forEach(([header, value]) => { newRow[headerMap[header] - 1] = value; });
  rowNumber = sheet.getLastRow() + 1;
  sheet.getRange(rowNumber, 1, 1, newRow.length).setValues([newRow]);
  const url = getPublicWebAppUrl_() + '?tracker=' + encodeURIComponent(trackerId) + '&token=' + encodeURIComponent(token);
  sheet.getRange(rowNumber, headerMap['Edit Link']).setValue(url);
  return { success: true, message: 'Your submission has been recorded.' };
}

function getStudentInternships_(spreadsheetId) {
  const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
  const sheet = ensureInternshipsSheet_(spreadsheet);
  const headers = ensureDataColumns_(sheet);
  if (sheet.getLastRow() < 2) return [];
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).getValues();
  const showDocuments = isSettingTrue_(getSettings_(spreadsheetId)['Show Supporting Documents to Students']);
  const index = Object.fromEntries(headers.map((header, i) => [header, i]));
  const formatDate = value => value instanceof Date
    ? Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd')
    : '';
  return rows.filter(row => row[index['Publish to Students']] === true || String(row[index['Publish to Students']]).toUpperCase() === 'TRUE')
    .map(row => ({
      provider: String(row[index['Opportunity Provider']] || ''),
      location: String(row[index['Location']] || ''),
      start_date: formatDate(row[index['Start Date']]),
      duration: row[index['Duration']] || '',
      duration_unit: String(row[index['Duration Unit']] || ''),
      intern_count: row[index['Number of Interns']] || '',
      housing_provided: Boolean(row[index['Housing Provided']]),
      meals_provided: Boolean(row[index['Meals Provided']]),
      car_requirement: String(row[index['Car Requirement']] || ''),
      compensation_frequency: String(row[index['Compensation Frequency']] || ''),
      compensation_amount: row[index['Compensation Amount (USD)']] || '',
      unpaid: Boolean(row[index['Unpaid Internship']]),
      overtime_available: Boolean(row[index['Overtime Available']]),
      application_deadline: formatDate(row[index['Application Deadline']]),
      contact_name: String(row[index['Provider Contact Name']] || ''),
      contact_email: String(row[index['Provider Contact Email']] || ''),
      description: String(row[index['Internship Description']] || ''),
      supporting_documents: showDocuments ? String(row[index['Supporting Documents']] || '') : ''
    }));
}

function getInternshipByEditToken_(spreadsheetId, token) {
  const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
  const sheet = ensureInternshipsSheet_(spreadsheet);
  if (sheet.getLastRow() < 2) return null;
  const headers = ensureDataColumns_(sheet);
  const tokenColumn = headers.indexOf('Edit Token') + 1;
  const values = sheet.getDataRange().getValues();
  const rowIndex = values.findIndex((row, index) => index > 0 && String(row[tokenColumn - 1]) === token);
  if (rowIndex < 1) return null;
  const row = values[rowIndex];
  const get = name => row[headers.indexOf(name)] ?? '';
  const dateString = value => value instanceof Date
    ? Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd')
    : '';
  return {
    edit_token: token,
    provider: get('Opportunity Provider'),
    location: get('Location'),
    start_date: dateString(get('Start Date')),
    duration: get('Duration'),
    duration_unit: get('Duration Unit'),
    intern_count: get('Number of Interns'),
    housing_provided: Boolean(get('Housing Provided')),
    meals_provided: Boolean(get('Meals Provided')),
    car_requirement: get('Car Requirement'),
    compensation_frequency: get('Compensation Frequency'),
    compensation_amount: get('Compensation Amount (USD)'),
    unpaid: Boolean(get('Unpaid Internship')),
    overtime_available: Boolean(get('Overtime Available')),
    application_deadline: dateString(get('Application Deadline')),
    contact_name: get('Provider Contact Name'),
    contact_email: get('Provider Contact Email'),
    description: get('Internship Description'),
    supporting_documents: get('Supporting Documents')
  };
}

function ensureInternshipsSheet_(spreadsheet) {
  let sheet = spreadsheet.getSheetByName(SHEET_NAME);
  if (!sheet) {
    const legacy = spreadsheet.getSheetByName('Internship Opportunities');
    if (legacy) {
      sheet = legacy;
      legacy.setName(SHEET_NAME);
    } else {
      const firstSheet = spreadsheet.getSheets()[0];
      if (firstSheet && firstSheet.getLastRow() === 0 && firstSheet.getLastColumn() === 0) {
        sheet = firstSheet;
        sheet.setName(SHEET_NAME);
      } else {
        sheet = spreadsheet.insertSheet(SHEET_NAME);
      }
    }
  }
  return sheet;
}

function ensureDataColumns_(sheet) {
  const lastColumn = Math.max(sheet.getLastColumn(), 1);
  let headers = sheet.getRange(1, 1, 1, lastColumn).getValues()[0].map(value => String(value || '').trim());
  if (!headers.some(Boolean)) headers = [];
  DATA_HEADERS.forEach(header => {
    if (!headers.includes(header)) {
      headers.push(header);
      sheet.getRange(1, headers.length).setValue(header);
    }
  });
  const publishIndex = headers.indexOf('Publish to Students') + 1;
  if (publishIndex > 0) {
    const checkboxRule = SpreadsheetApp.newDataValidation().requireCheckbox().build();
    sheet.getRange(2, publishIndex, Math.max(sheet.getMaxRows() - 1, 1), 1).setDataValidation(checkboxRule);
    if (sheet.getLastRow() > 1) {
      const range = sheet.getRange(2, publishIndex, sheet.getLastRow() - 1, 1);
      const values = range.getValues();
      let changed = false;
      values.forEach(row => {
        if (row[0] === '') {
          row[0] = false;
          changed = true;
        }
      });
      if (changed) range.setValues(values);
    }
  }
  return headers;
}

function ensureSettingsSheet_(spreadsheet) {
  let sheet = spreadsheet.getSheetByName(SETTINGS_SHEET_NAME);
  if (!sheet) sheet = spreadsheet.insertSheet(SETTINGS_SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, 2).setValues([['Setting', 'Value']]);
    sheet.getRange(2, 1, DEFAULT_SETTINGS.length, 2).setValues(DEFAULT_SETTINGS);
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, 2);
  } else {
    const existing = getSettingsFromSheet_(sheet);
    DEFAULT_SETTINGS.forEach(([key, value]) => {
      if (!(key in existing)) sheet.appendRow([key, value]);
    });
  }

  const checkboxKeys = ['Public Listings Enabled', 'Show Supporting Documents to Students'];
  const settingRows = sheet.getDataRange().getValues();
  settingRows.forEach((row, index) => {
    const key = String(row[0] || '').trim();
    if (checkboxKeys.includes(key)) {
      const cell = sheet.getRange(index + 1, 2);
      if (typeof row[1] !== 'boolean') {
        cell.setValue(String(row[1]).toUpperCase() === 'TRUE');
      }
      cell.setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
    }
  });
  return sheet;
}

function getSettings_(spreadsheetId) {
  const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
  const sheet = ensureSettingsSheet_(spreadsheet);
  return getSettingsFromSheet_(sheet);
}

function getSettingsFromSheet_(sheet) {
  const values = sheet.getDataRange().getValues();
  const settings = {};
  values.slice(1).forEach(row => {
    const key = String(row[0] || '').trim();
    if (key) settings[key] = row[1] == null ? '' : row[1];
  });
  return settings;
}

function setSetting_(sheet, key, value) {
  const values = sheet.getDataRange().getValues();
  const rowIndex = values.findIndex((row, index) => index > 0 && String(row[0]).trim() === key);
  if (rowIndex >= 1) sheet.getRange(rowIndex + 1, 2).setValue(value);
  else sheet.appendRow([key, value]);
}

function isSettingTrue_(value) {
  return value === true || String(value).toUpperCase() === 'TRUE' || String(value).toLowerCase() === 'yes';
}

function getSupportingDocumentsFolder_(spreadsheetId) {
  const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
  const settingsSheet = ensureSettingsSheet_(spreadsheet);
  const settings = getSettingsFromSheet_(settingsSheet);
  let folder = null;
  const folderId = settings['Supporting Documents Folder ID'];
  if (folderId) {
    try { folder = DriveApp.getFolderById(folderId); } catch (error) {}
  }
  if (!folder) {
    const department = settings['Department Name'] || 'Department';
    folder = DriveApp.createFolder('NBSS Internship Documents - ' + department);
    setSetting_(settingsSheet, 'Supporting Documents Folder ID', folder.getId());
  }

  // Keep the document folder accessible to the people who can manage this tracker.
  const editorEmails = spreadsheet.getEditors()
    .map(user => user.getEmail())
    .filter(Boolean);
  const owner = spreadsheet.getOwner();
  if (owner && owner.getEmail()) editorEmails.push(owner.getEmail());
  const executingEmail = Session.getEffectiveUser().getEmail().toLowerCase();
  const uniqueEmails = [...new Set(editorEmails)]
    .filter(email => email.toLowerCase() !== executingEmail);
  if (uniqueEmails.length) {
    try {
      folder.addEditors(uniqueEmails);
    } catch (error) {
      Logger.log('Unable to synchronize all spreadsheet collaborators to the document folder: ' + error.message);
    }
  }
  return folder;
}

function registerTracker_(trackerId, spreadsheetId) {
  PropertiesService.getScriptProperties().setProperty('TRACKER_' + trackerId, spreadsheetId);
}

function getTracker_(trackerId) {
  if (!trackerId) return null;
  const spreadsheetId = PropertiesService.getScriptProperties().getProperty('TRACKER_' + trackerId);
  return spreadsheetId ? { trackerId: trackerId, spreadsheetId: spreadsheetId } : null;
}

function getTrackerIdForSpreadsheet_(spreadsheetId) {
  const properties = PropertiesService.getScriptProperties().getProperties();
  const entry = Object.keys(properties).find(key =>
    key.indexOf('TRACKER_') === 0 && properties[key] === spreadsheetId
  );
  return entry ? entry.substring('TRACKER_'.length) : '';
}

function requireCurrentTrackerId_() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const trackerId = spreadsheet ? getTrackerIdForSpreadsheet_(spreadsheet.getId()) : '';
  if (!trackerId) throw new Error('This spreadsheet has not been initialized. Use NBSS Internship Tracker → Initialize this spreadsheet.');
  return trackerId;
}

function safeJson_(value) {
  return JSON.stringify(value).replace(/</g, '\\u003c').replace(/\u2028/g, '\\u2028').replace(/\u2029/g, '\\u2029');
}
