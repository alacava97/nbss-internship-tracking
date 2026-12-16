// ============================================================================
// CONFIGURATION
// Script Properties used to locate the central database and deployed web app.
const DB_PROPERTY = 'NBSS_CENTRAL_SPREADSHEET_ID';
const WEB_APP_URL_PROPERTY = 'NBSS_WEB_APP_URL';
const STUDENT_EMAIL_DOMAIN = '@nbss.edu';
// Database tab names and their required column headers.
const SHEETS = {
  Departments: [
    'Department ID',
    'Department Name',
    'Active',
    'Application Title',
    'Submission Page Intro',
    'Student Page Title',
    'Student Page Intro',
    'Contact Email',
    'Public Listings Enabled',
    'Show Supporting Documents to Students',
    'Supporting Documents Folder ID',
    'Provider Form URL',
    'Student Portal URL',
    'Faculty Portal URL'
  ],
  Internships: [
    'Submitted At',
    'Department ID',
    'Opportunity ID',
    'Opportunity Provider',
    'Location',
    'Start Date',
    'Duration',
    'Duration Unit',
    'Number of Interns',
    'Housing Provided',
    'Meals Provided',
    'Car Requirement',
    'Compensation Frequency',
    'Compensation Amount (USD)',
    'Unpaid Internship',
    'Overtime Available',
    'Application Deadline',
    'Provider Contact Name',
    'Provider Contact Email',
    'Internship Description',
    'Supporting Documents',
    'Edit Token',
    'Edit Token Expires At',
    'Edit Link',
    'Publish to Students',
    'Faculty Review Status',
    'Faculty Review Notes',
    'Reviewed By',
    'Reviewed At'
  ],
  Administrators: ['Email','Added At'],
  Faculty: ['Department ID','Faculty Email','Added At'],
};

// ============================================================================
// SPREADSHEET INITIALIZATION
// Add the database maintenance command to the bound spreadsheet menu.
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Internship Tracker')
    .addItem('Initialize / repair database', 'initializeCentralDatabase')
    .addToUi();
}

// Initialize or repair the central spreadsheet, then refresh department links and formatting.
function initializeCentralDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Open this Apps Script project from the new central spreadsheet using Extensions → Apps Script.');
  PropertiesService.getScriptProperties().setProperty(DB_PROPERTY, ss.getId());
  Object.keys(SHEETS).forEach(name => {
    ensureSheet_(ss, name, SHEETS[name]);
  });
  seedDepartment_(ss);
  seedAdministrator_(ss);
  validateDepartments_(ss);
  applyDepartmentIdValidation_(ss.getSheetByName('Departments'));
  let urlWarning = '';
  try {
    refreshDepartmentUrls_(ss);
  } catch (error) {
    urlWarning = '\n\nDepartment URLs were not refreshed: ' + error.message + '\nDeploy the web app, then run Initialize / repair database again.';
  }
  formatDatabase_(ss);
  SpreadsheetApp.getUi().alert('Central internship database is ready in "' + ss.getName() + '".' + urlWarning);
  return ss.getUrl();
}

// Run manually as the deployment owner to authorize access to the central spreadsheet.
function authorizeCentralSpreadsheetAccess() {
  const spreadsheetId = PropertiesService
    .getScriptProperties()
    .getProperty(DB_PROPERTY);

  if (!spreadsheetId) {
    throw new Error('The central spreadsheet ID is not configured. Run Initialize / repair database first.');
  }

  const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
  Logger.log('Connected to central spreadsheet: ' + spreadsheet.getName());
}

// ============================================================================
// WEB APP ROUTING AND DEPARTMENT URLS
// Decode the URL-safe wrapper used for session tokens in the browser address bar.
function doGet(e) {
  try {
    const p = e && e.parameter ? e.parameter : {};

    // OAuth returns to the deployed web app, which executes as its owner.
    // This avoids the Apps Script /usercallback endpoint, which requires
    // the visitor to authorize the Apps Script project itself.
    if (p.code || p.error) return handleGoogleOAuthCallback_(e);
    if (String(p.view || '').toLowerCase() === 'admin') {
      return HtmlService.createHtmlOutputFromFile('admin')
        .setTitle('Department Management')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1');
    }
    // A bare /exec URL has no department context; show a helpful message
    // instead of attempting to look up an empty department ID.
    if (!String(p.department || '').trim()) {
      return HtmlService.createHtmlOutput(
        'Welcome to the NBSS Internship Portal. Use the department-specific link provided by your department.'
      ).setTitle('NBSS Internship Portal');
    }

    const id = normalizeId_(p.department);
    const dept = getDepartment_(id);
    if (!dept || !truth_(dept.Active)) {
      return HtmlService.createHtmlOutput(
        'This department portal is unavailable. Contact the department for the correct link.'
      );
    }
    const settings = departmentSettings_(dept);
    if (String(p.view || '').toLowerCase() === 'faculty') {
      const t = HtmlService.createTemplateFromFile('faculty');
      t.departmentId = id;
      t.departmentName = String(dept['Department Name'] || 'Department');
      return t.evaluate()
        .setTitle(String(dept['Department Name'] || 'Department') + ' Faculty Internship Management')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1');
    }
    if (String(p.view || '').toLowerCase() === 'students') {
      if (!truth_(dept['Public Listings Enabled'])) {
        return HtmlService.createHtmlOutput(
          'Student access is not currently enabled for this department.'
        );
      }
      const t = HtmlService.createTemplateFromFile('students');
      t.departmentId = id;
      t.settingsJson = json_(settings);
      return t.evaluate()
        .setTitle(settings['Student Page Title'])
        .addMetaTag('viewport', 'width=device-width, initial-scale=1');
    }
    const token = String(p.token || '');
    const record = token ? getOpportunityByToken_(id, token) : null;
    if (token && !record) {
      return HtmlService.createHtmlOutput('This edit link is invalid or has expired.');
    }
    const t = HtmlService.createTemplateFromFile('form');
    t.departmentId = id;
    t.trackerId = id;
    t.settings = settings;
    t.settingsJson = json_(settings);
    t.initialDataJson = json_(record || {});
    t.isEditing = Boolean(record);
    return t.evaluate()
      .setTitle(record ? 'Update Internship Information' : settings['Application Title'])
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } catch (err) {
    return HtmlService.createHtmlOutput(
      'The internship portal could not be loaded. ' + escapeHtml_(err.message)
    );
  }
}

// Return the canonical deployed /exec URL, using the saved property as a fallback.
function webAppUrl_() {
  const deployed = ScriptApp.getService().getUrl();
  if (deployed) return canonicalWebAppUrl_(deployed);

  const saved = PropertiesService.getScriptProperties().getProperty(WEB_APP_URL_PROPERTY);
  if (saved) return canonicalWebAppUrl_(saved);

  throw new Error('The web app URL is unavailable. Deploy the project as a web app or set the NBSS_WEB_APP_URL script property.');
}

function googleOAuthCallbackUrl_() {
  // Use the deployed web app endpoint. It executes as the deployment owner,
  // so visitors do not need to authorize this Apps Script project.
  return webAppUrl_();
}

function canonicalWebAppUrl_(value) {
  const url = String(value || '').trim();

  // Normalize deployment URLs before using them in provider and student links.
  // OAuth callbacks use googleOAuthCallbackUrl_(), not this deployment URL.
  // Apps Script can report the editor test deployment (/dev). OAuth and
  // public portal links must use the stable deployed web app endpoint (/exec).
  const match = url.match(
    /^https:\/\/script\.google\.com\/(?:a\/[^/]+\/)?macros\/s\/([^/?#]+)\/(?:exec|dev)\/?$/
  );

  if (!match) {
    throw new Error('Apps Script returned an unsupported web app URL: ' + (url || '(empty)'));
  }

  return 'https://script.google.com/macros/s/' + match[1] + '/exec';
}

// Build a department-specific portal URL with safely encoded query parameters.
function portalUrl_(departmentId, params) {
  const query = Object.keys(params || {}).map(key =>
    encodeURIComponent(key) + '=' + encodeURIComponent(String(params[key]))
  );
  query.unshift('department=' + encodeURIComponent(normalizeId_(departmentId)));
  return webAppUrl_() + '?' + query.join('&');
}

// Write provider-form and student-portal hyperlinks into each department row.
function refreshDepartmentUrls_(ss) {
  const sh = ss.getSheetByName('Departments');
  if (!sh) throw new Error('The Departments sheet is missing.');
  if (sh.getLastRow() < 2) return 0;

  validateDepartments_(ss);
  const headers = headers_(sh);
  const idCol = headers.indexOf('Department ID') + 1;
  const providerCol = headers.indexOf('Provider Form URL') + 1;
  const studentCol = headers.indexOf('Student Portal URL') + 1;
  const facultyCol = headers.indexOf('Faculty Portal URL') + 1;
  if (!idCol || !providerCol || !studentCol || !facultyCol) {
    throw new Error('The Departments sheet is missing one or more required URL columns.');
  }

  // Fail visibly if there is no valid deployed /exec URL instead of leaving stale links in place.
  const base = webAppUrl_();
  const richLink = url => SpreadsheetApp.newRichTextValue().setText(url).setLinkUrl(url).build();
  const values = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
  let updated = 0;

  values.forEach((row, index) => {
    const rawId = String(row[idCol - 1] || '').trim();
    const providerCell = sh.getRange(index + 2, providerCol);
    const studentCell = sh.getRange(index + 2, studentCol);
    if (!rawId) {
      providerCell.clearContent();
      studentCell.clearContent();
      sh.getRange(index + 2, facultyCol).clearContent();
      return;
    }
    const id = normalizeId_(rawId);
    const providerUrl = base + '?department=' + encodeURIComponent(id);
    const studentUrl = base + '?department=' + encodeURIComponent(id) + '&view=students';
    const facultyUrl = base + '?department=' + encodeURIComponent(id) + '&view=faculty';
    providerCell.setRichTextValue(richLink(providerUrl));
    studentCell.setRichTextValue(richLink(studentUrl));
    sh.getRange(index + 2, facultyCol).setRichTextValue(richLink(facultyUrl));
    updated++;
  });
  return updated;
}
function saveInternshipOpportunity(departmentId, data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
  const dept = requireDepartment_(departmentId);
  if (!data || typeof data !== 'object' || Array.isArray(data)) throw new Error('No internship information was received.');

  const required = ['provider','contact_name','contact_email','description','location','start_date','duration','duration_unit','intern_count','application_deadline','car_requirement'];
  required.forEach(field => {
    if ((typeof data[field] !== 'string' && typeof data[field] !== 'number') || String(data[field]).trim() === '') {
      throw new Error('Please complete all required fields.');
    }
  });

  const textLimits = { provider:200, contact_name:160, contact_email:254, description:12000, location:200 };
  Object.keys(textLimits).forEach(field => {
    if (String(data[field]).length > textLimits[field]) throw new Error('One or more text fields exceed the permitted length.');
  });
  const email = normalizeEmail_(data.contact_email);
  if (!validEmail_(email)) throw new Error('Enter a valid contact email.');
  if (!['days','weeks','months'].includes(String(data.duration_unit))) throw new Error('Select a valid internship duration unit.');
  if (!Number.isInteger(Number(data.duration)) || Number(data.duration) < 1 || Number(data.duration) > 3650) throw new Error('Enter a valid internship duration.');
  if (!Number.isInteger(Number(data.intern_count)) || Number(data.intern_count) < 1 || Number(data.intern_count) > 1000) throw new Error('Enter a valid number of interns.');
  if (!['not_required','recommended','required'].includes(String(data.car_requirement))) throw new Error('Select a valid car requirement.');

  ['housing_provided','meals_provided','unpaid','overtime_available'].forEach(field => {
    if (typeof data[field] !== 'boolean') throw new Error('The submission contains an invalid checkbox value. Refresh the form and try again.');
  });
  if (!data.unpaid) {
    if (!['hourly','weekly','lump_sum'].includes(String(data.compensation_frequency))) throw new Error('Select a valid compensation period.');
    if (data.compensation_amount === '' || data.compensation_amount == null ||
        !Number.isFinite(Number(data.compensation_amount)) || Number(data.compensation_amount) < 0 ||
        Number(data.compensation_amount) > 10000000) {
      throw new Error('Enter a valid compensation amount or select Unpaid internship.');
    }
  }

  function parseDate(value) {
    const match = String(value || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!match) throw new Error('Enter valid dates.');
    const year = Number(match[1]), month = Number(match[2]), day = Number(match[3]);
    const parsed = new Date(year, month - 1, day, 12);
    if (parsed.getFullYear() !== year || parsed.getMonth() !== month - 1 || parsed.getDate() !== day) {
      throw new Error('Enter valid dates.');
    }
    return parsed;
  }
  const startDate = parseDate(data.start_date);
  const deadline = parseDate(data.application_deadline);

  const sh = db_().getSheetByName('Internships');
  const headers = headers_(sh);
  const rows = sh.getDataRange().getValues();
  const ix = Object.fromEntries(headers.map((header, index) => [header, index]));
  const editToken = String(data.edit_token || '');
  let rowNo = 0;
  if (editToken) {
    for (let i = 1;
     i < rows.length;
     i++) {
      if (String(rows[i][ix['Edit Token']]) === editToken &&
          normalizeId_(rows[i][ix['Department ID']]) === normalizeId_(departmentId)) {
        rowNo = i + 1;
        break;
      }
    }
    if (!rowNo) throw new Error('This edit link is invalid or has expired.');
    const expiryIndex = ix['Edit Token Expires At'];
    if (expiryIndex != null && rows[rowNo - 1][expiryIndex] &&
        (!Number.isFinite(new Date(rows[rowNo - 1][expiryIndex]).getTime()) || new Date(rows[rowNo - 1][expiryIndex]).getTime() <= Date.now())) {
      throw new Error('This edit link has expired. Contact the department for assistance.');
    }
  }

  const old = rowNo ? rows[rowNo - 1] : [];
  const priorDocs = String(rowNo && old[ix['Supporting Documents']] || '').split(/\r?\n/).filter(Boolean);
  const removedValues = data.remove_supporting_documents == null ? [] : data.remove_supporting_documents;
  if (!Array.isArray(removedValues) || removedValues.some(value => typeof value !== 'string')) {
    throw new Error('The document-removal request is invalid.');
  }
  const removed = new Set(removedValues);
  if (removed.size && !removedValues.every(entry => priorDocs.includes(entry))) {
    throw new Error('The document-removal request contains an unrecognized document.');
  }
  const docs = priorDocs.filter(entry => !removed.has(entry));
  const uploads = data.supporting_documents == null ? [] : data.supporting_documents;
  if (!Array.isArray(uploads) || uploads.length > 10) throw new Error('You may attach no more than 10 documents at a time.');
  if (!rowNo && !uploads.length) throw new Error('Attach at least one supporting document.');

  const allowed = {
    pdf: ['application/pdf'],
    doc: ['application/msword','application/octet-stream'],
    docx: ['application/vnd.openxmlformats-officedocument.wordprocessingml.document','application/octet-stream'],
    txt: ['text/plain','application/octet-stream'],
    rtf: ['application/rtf','text/rtf','application/octet-stream'],
    jpg: ['image/jpeg'],
    jpeg: ['image/jpeg'],
    png: ['image/png']
  };
  let totalBytes = 0;
  let totalEncodedBytes = 0;
  const validatedUploads = uploads.map(file => {
    if (!file || typeof file.name !== 'string' || typeof file.data !== 'string') {
      throw new Error('A supporting document could not be read.');
    }
    const name = file.name.trim();
    const extensionMatch = name.toLowerCase().match(/\.([a-z0-9]+)$/);
    const extension = extensionMatch && extensionMatch[1];
    if (!extension || !allowed[extension] || name.length > 180 || /[\\/\r\n]/.test(name)) {
      throw new Error('Unsupported document type or filename: ' + name);
    }
    const mimeType = String(file.mimeType || 'application/octet-stream').toLowerCase();
    if (!allowed[extension].includes(mimeType)) throw new Error('The file type does not match its filename: ' + name);
    if (file.data.length > 14 * 1024 * 1024) throw new Error('Each supporting document must be smaller than 10 MB.');
    totalEncodedBytes += file.data.length;
    if (totalEncodedBytes > 28 * 1024 * 1024) throw new Error('The combined size of supporting documents must be 20 MB or less.');
    if (!/^[A-Za-z0-9+/]*={0,2}$/.test(file.data) || file.data.length % 4 === 1) {
      throw new Error('A supporting document could not be decoded: ' + name);
    }
    let bytes;
    try { bytes = Utilities.base64Decode(file.data);
     } catch (error) { throw new Error('A supporting document could not be decoded: ' + name);
     }
    if (!bytes.length || bytes.length > 10 * 1024 * 1024) throw new Error('Each supporting document must be smaller than 10 MB.');
    const signature = bytes.slice(0, 8).map(byte => (byte + 256) % 256);
    const startsWith = prefix => prefix.every((byte, index) => signature[index] === byte);
    if (extension === 'pdf' && !startsWith([37,80,68,70,45])) throw new Error('The file contents do not appear to be a valid PDF: ' + name);
    if ((extension === 'jpg' || extension === 'jpeg') && !startsWith([255,216,255])) throw new Error('The file contents do not appear to be a valid JPEG image: ' + name);
    if (extension === 'png' && !startsWith([137,80,78,71,13,10,26,10])) throw new Error('The file contents do not appear to be a valid PNG image: ' + name);
    if (extension === 'doc' && !startsWith([208,207,17,224])) throw new Error('The file contents do not appear to be a valid Word document: ' + name);
    if (extension === 'docx' && !startsWith([80,75,3,4])) throw new Error('The file contents do not appear to be a valid DOCX document: ' + name);
    if (extension === 'rtf' && !String.fromCharCode.apply(null, bytes.slice(0, 5)).startsWith('{\\rtf')) throw new Error('The file contents do not appear to be a valid RTF document: ' + name);
    if (extension === 'txt' && bytes.some(byte => byte === 0)) throw new Error('Text files cannot contain binary data: ' + name);
    totalBytes += bytes.length;
    return { name:name, mimeType:mimeType, bytes:bytes };
  });
  if (totalBytes > 20 * 1024 * 1024) throw new Error('The combined size of supporting documents must be 20 MB or less.');

  const token = editToken || Utilities.getUuid();
  const expiryIndex = ix['Edit Token Expires At'];
  const tokenExpiry = rowNo && expiryIndex != null && old[expiryIndex]
    ? old[expiryIndex]
    : new Date(Date.now() + 90 * 24 * 60 * 60 * 1000);
  const editLink = portalUrl_(departmentId, { token:token });

  // All field, date, and file validation is complete before creating Drive files.
  const createdFiles = [];
  try {
    if (validatedUploads.length) {
      const folder = departmentFolder_(dept);
      validatedUploads.forEach(upload => {
        const file = folder.createFile(Utilities.newBlob(upload.bytes, upload.mimeType, upload.name));
        createdFiles.push(file);
        file.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW);
        docs.push(file.getName() + ': ' + file.getUrl());
      });
    }

    const record = {
      'Submitted At': rowNo ? old[ix['Submitted At']] : new Date(),
      'Department ID': normalizeId_(departmentId),
      'Opportunity ID': rowNo ? old[ix['Opportunity ID']] : Utilities.getUuid(),
      'Opportunity Provider': safeCell_(data.provider),
      'Location': safeCell_(data.location),
      'Start Date': startDate,
      'Duration': Number(data.duration),
      'Duration Unit': String(data.duration_unit),
      'Number of Interns': Number(data.intern_count),
      'Housing Provided': data.housing_provided,
      'Meals Provided': data.meals_provided,
      'Car Requirement': String(data.car_requirement),
      'Compensation Frequency': data.unpaid ? '' : String(data.compensation_frequency),
      'Compensation Amount (USD)': data.unpaid ? '' : Number(data.compensation_amount),
      'Unpaid Internship': data.unpaid,
      'Overtime Available': data.overtime_available,
      'Application Deadline': deadline,
      'Provider Contact Name': safeCell_(data.contact_name),
      'Provider Contact Email': email,
      'Internship Description': safeCell_(data.description),
      'Supporting Documents': docs.join('\n'),
      'Edit Token': token,
      'Edit Token Expires At': tokenExpiry,
      'Edit Link': editLink,
      'Publish to Students': rowNo ? truth_(old[ix['Publish to Students']]) : false,
      'Faculty Review Status': rowNo ? (old[ix['Faculty Review Status']] || 'Pending') : 'Pending',
      'Faculty Review Notes': rowNo ? (old[ix['Faculty Review Notes']] || '') : '',
      'Reviewed By': rowNo ? (old[ix['Reviewed By']] || '') : '',
      'Reviewed At': rowNo ? (old[ix['Reviewed At']] || '') : ''
    };
    const output = headers.map(header => {
      if (Object.prototype.hasOwnProperty.call(record, header)) return record[header];
      return rowNo && ix[header] != null ? old[ix[header]] : '';
    });
    if (rowNo) sh.getRange(rowNo, 1, 1, headers.length).setValues([output]);
    else {
      rowNo = sh.getLastRow() + 1;
      sh.getRange(rowNo, 1, 1, headers.length).setValues([output]);
    }

  } catch (error) {
    createdFiles.forEach(file => { try { file.setTrashed(true);
     } catch (ignored) {} });
    throw error;
  }

  let cleanupWarning = false;
  if (removed.size) cleanupWarning = trashRemovedDocuments_(dept, Array.from(removed)) > 0;
  return {
    success: true,
    message: (editToken ? 'Your changes have been saved.' : 'Your submission has been recorded.') +
      (cleanupWarning ? ' One or more removed documents could not be moved to Drive trash; notify the administrator.' : '')
  };
  } finally {
    lock.releaseLock();
  }
}
function getGoogleAuthorizationUrl(departmentId, flowId) {
  requireDepartment_(departmentId);

  const flow = String(flowId || '');
  if (!/^[A-Za-z0-9_-]{32,128}$/.test(flow)) {
    throw new Error('The sign-in request is invalid. Please try again.');
  }

  const properties = PropertiesService.getScriptProperties();
  const clientId = properties.getProperty('NBSS_GOOGLE_OAUTH_CLIENT_ID');
  if (!clientId || !properties.getProperty('NBSS_GOOGLE_OAUTH_CLIENT_SECRET')) {
    throw new Error('Google sign-in is not configured. The administrator must add the OAuth client ID and client secret in Script Properties.');
  }

  const redirectUri = googleOAuthCallbackUrl_();
  const state =
    Utilities.getUuid().replace(/-/g, '') +
    Utilities.getUuid().replace(/-/g, '');

  CacheService.getScriptCache().put(
    'nbss_oauth_state_' + state,
    JSON.stringify({
      departmentId: normalizeId_(departmentId),
      flowId: flow,
      purpose: 'student'
    }),
    600
  );

  const params = {
    client_id: clientId,
    response_type: 'code',
    redirect_uri: redirectUri,
    scope: 'openid email',
    state: state,
    prompt: 'select_account',
    access_type: 'online'
  };

  const query = Object.keys(params)
    .map(key =>
      encodeURIComponent(key) + '=' + encodeURIComponent(params[key])
    )
    .join('&');

  return 'https://accounts.google.com/o/oauth2/v2/auth?' + query;
}


// Start the administrator sign-in flow. The account must already be on the administrator list.
function getAdminAuthorizationUrl(flowId) {
  const flow = String(flowId || '');
  if (!/^[A-Za-z0-9_-]{32,128}$/.test(flow)) throw new Error('The sign-in request is invalid. Please try again.');
  const properties = PropertiesService.getScriptProperties();
  const clientId = properties.getProperty('NBSS_GOOGLE_OAUTH_CLIENT_ID');
  if (!clientId || !properties.getProperty('NBSS_GOOGLE_OAUTH_CLIENT_SECRET')) {
    throw new Error('Google sign-in is not configured. Add the OAuth client ID and secret in Script Properties.');
  }
  const state = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  CacheService.getScriptCache().put('nbss_oauth_state_' + state, JSON.stringify({
    departmentId: 'admin-console',
    flowId: flow,
    purpose: 'admin'
  }), 600);
  const params = {
    client_id: clientId,
    response_type: 'code',
    redirect_uri: googleOAuthCallbackUrl_(),
    scope: 'openid email',
    state: state,
    prompt: 'select_account',
    access_type: 'online'
  };
  return 'https://accounts.google.com/o/oauth2/v2/auth?' +
    Object.keys(params).map(key => encodeURIComponent(key) + '=' + encodeURIComponent(params[key])).join('&');
}

// Validate an administrator ticket and current administrator membership on every request.
function verifyAdministratorSession_(ticket) {
  const session = verifyStudentSessionToken_(ticket);
  if (session.departmentId !== 'admin-console') throw new Error('This session is not authorized for Department Management.');
  if (!isAdministrator_(session.email)) throw new Error('Your administrator access has been revoked. Sign in with an authorized account.');
  return session;
}
function requireAdministrator_(ticket) {
  return verifyAdministratorSession_(ticket);
}
function isAdministrator_(email) {
  const normalized = normalizeEmail_(email);
  return getRows_('Administrators').some(row => normalizeEmail_(row.Email) === normalized);
}
function getDepartmentManagementData(ticket) {
  const session = requireAdministrator_(ticket);
  const spreadsheet = db_();

  // Read each table once. Avoid reopening the spreadsheet for every
  // department while assembling the management page.
  const readTable = name => {
    const sheet = spreadsheet.getSheetByName(name);
    if (!sheet) throw new Error('Missing database tab: ' + name);
    const values = sheet.getDataRange().getValues();
    if (values.length < 2) return [];
    const headers = values[0];
    return values.slice(1)
      .filter(row => row.some(value => value !== '' && value !== null))
      .map(row => Object.fromEntries(headers.map((header, index) => {
        const value = row[index];
        return [header, value instanceof Date ? formatDate_(value) : value];
      })));
  };

  const departmentRows = readTable('Departments');
  const facultyRows = readTable('Faculty');
  const administratorRows = readTable('Administrators');
  const facultyByDepartment = Object.create(null);

  facultyRows.forEach(row => {
    const id = normalizeId_(row['Department ID']);
    if (!id) return;
    if (!facultyByDepartment[id]) facultyByDepartment[id] = [];
    const email = normalizeEmail_(row['Faculty Email']);
    if (email) facultyByDepartment[id].push(email);
  });

  const departments = departmentRows
    // Blank spreadsheet rows are not department records.
    .filter(dept => String(dept['Department ID'] || '').trim() !== '')
    .map(dept => {
    const id = normalizeId_(dept['Department ID']);
    return {
      id: String(dept['Department ID'] || ''),
      name: String(dept['Department Name'] || ''),
      active: truth_(dept.Active),
      contactEmail: String(dept['Contact Email'] || ''),
      publicListingsEnabled: truth_(dept['Public Listings Enabled']),
      providerUrl: String(dept['Provider Form URL'] || ''),
      studentUrl: String(dept['Student Portal URL'] || ''),
      facultyUrl: String(dept['Faculty Portal URL'] || ''),
      faculty: facultyByDepartment[id] || []
    };
  });

  return {
    email: session.email,
    administrators: administratorRows.map(row => normalizeEmail_(row.Email)).filter(Boolean).sort(),
    departments: departments
  };
}
function saveDepartment(ticket, data) {
  requireAdministrator_(ticket);
  if (!data || typeof data !== 'object') throw new Error('Department information is required.');
  const id = String(data.id || '').trim().toLowerCase();
  const name = String(data.name || '').trim();
  if (!/^[a-z0-9]+(?:-[a-z0-9]+)*$/.test(id)) throw new Error('Department ID must use lowercase letters, numbers, and single hyphens.');
  if (!name || name.length > 120) throw new Error('Enter a department name of no more than 120 characters.');
  const contactEmail = normalizeEmail_(data.contactEmail || '');
  webAppUrl_();
  if (contactEmail && (!validEmail_(contactEmail) || !contactEmail.endsWith(STUDENT_EMAIL_DOMAIN))) {
    throw new Error('Contact email must be a valid @nbss.edu address.');
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const spreadsheet = db_();
    validateDepartments_(spreadsheet);
    const sh = spreadsheet.getSheetByName('Departments');
    const headers = headers_(sh);
    const rows = sh.getDataRange().getValues();
    let rowNo = 0;
    let matchingRows = 0;
    for (let i = 1;
     i < rows.length;
     i++) {
      const existingId = normalizeId_(rows[i][headers.indexOf('Department ID')]);
      if (existingId === id) {
        matchingRows++;
        rowNo = i + 1;
      }
    }
    if (matchingRows > 1) throw new Error('This department ID already appears more than once. Repair the duplicate rows before saving.');
    const existing = rowNo ? rows[rowNo - 1] : [];
    const record = {
      'Department ID': id,
      'Department Name': name,
      'Active': rowNo ? data.active === true : true,
      'Contact Email': contactEmail,
      'Public Listings Enabled': rowNo ? data.publicListingsEnabled !== false : true
    };
    const output = headers.map((header, index) =>
      Object.prototype.hasOwnProperty.call(record, header) ? record[header] : (rowNo ? existing[index] : '')
    );
    if (rowNo) sh.getRange(rowNo, 1, 1, headers.length).setValues([output]);
    else sh.appendRow(output);
    validateDepartments_(spreadsheet);
    applyDepartmentIdValidation_(sh);
    refreshDepartmentUrls_(spreadsheet);
  } finally {
    lock.releaseLock();
  }
  return getDepartmentManagementData(ticket);
}
function saveDepartmentFaculty(ticket, departmentId, facultyEmails) {
  requireAdministrator_(ticket);
  const id = String(departmentId || '').trim().toLowerCase();
  if (!/^[a-z0-9]+(?:-[a-z0-9]+)*$/.test(id) || !getDepartment_(id)) throw new Error('Select a valid department.');
  if (!Array.isArray(facultyEmails) || facultyEmails.length > 100) throw new Error('The faculty list is invalid.');
  const emails = facultyEmails.map(normalizeEmail_);
  if (emails.some(email => !validEmail_(email) || !email.endsWith(STUDENT_EMAIL_DOMAIN))) {
    throw new Error('Every faculty member must have a valid @nbss.edu email address.');
  }
  if (new Set(emails).size !== emails.length) throw new Error('Remove duplicate faculty email addresses.');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = db_().getSheetByName('Faculty');
    const values = sh.getDataRange().getValues();
    const headers = values[0];
    const departmentIndex = headers.indexOf('Department ID');
    const emailIndex = headers.indexOf('Faculty Email');
    const retained = values.slice(1).filter(row => normalizeId_(row[departmentIndex]) !== id);
    const output = retained.concat(emails.map(email => [id, email, new Date()]));
    sh.clearContents();
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    if (output.length) sh.getRange(2, 1, output.length, headers.length).setValues(output);
  } finally {
    lock.releaseLock();
  }
  return getDepartmentManagementData(ticket);
}
function addAdministrator(ticket, emailValue) {
  const session = requireAdministrator_(ticket);
  const email = normalizeEmail_(emailValue);
  if (!validEmail_(email) || !email.endsWith(STUDENT_EMAIL_DOMAIN)) throw new Error('Enter a valid @nbss.edu email address.');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = db_().getSheetByName('Administrators');
    const current = getRows_('Administrators').map(row => normalizeEmail_(row.Email)).filter(Boolean);
    if (!current.includes(email)) sh.appendRow([email, new Date()]);
  } finally {
    lock.releaseLock();
  }
  return getDepartmentManagementData(ticket);
}
function removeAdministrator(ticket, emailValue) {
  const session = requireAdministrator_(ticket);
  const email = normalizeEmail_(emailValue);
  if (email === normalizeEmail_(session.email)) throw new Error('You cannot revoke your own administrator access. Another administrator must remove it if necessary.');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = db_().getSheetByName('Administrators');
    const rows = getRows_('Administrators');
    const remaining = rows.map(row => normalizeEmail_(row.Email)).filter(value => value && value !== email);
    if (!remaining.length) throw new Error('At least one administrator must always retain access.');
    const values = sh.getDataRange().getValues();
    const headers = values[0];
    const emailIndex = headers.indexOf('Email');
    const kept = values.slice(1).filter(row => normalizeEmail_(row[emailIndex]) !== email);
    sh.clearContents();
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    if (kept.length) sh.getRange(2, 1, kept.length, headers.length).setValues(kept);
  } finally {
    lock.releaseLock();
  }
  return getDepartmentManagementData(ticket);
}

// Start faculty sign-in for one department. Membership is checked again after Google verifies the account.
function getFacultyAuthorizationUrl(departmentId, flowId) {
  const dept = requireDepartment_(departmentId);
  const flow = String(flowId || '');
  if (!/^[A-Za-z0-9_-]{32,128}$/.test(flow)) throw new Error('The sign-in request is invalid. Please try again.');
  const properties = PropertiesService.getScriptProperties();
  const clientId = properties.getProperty('NBSS_GOOGLE_OAUTH_CLIENT_ID');
  if (!clientId || !properties.getProperty('NBSS_GOOGLE_OAUTH_CLIENT_SECRET')) {
    throw new Error('Google sign-in is not configured. Add the OAuth client ID and secret in Script Properties.');
  }
  const state = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  CacheService.getScriptCache().put('nbss_oauth_state_' + state, JSON.stringify({
    departmentId: normalizeId_(departmentId), flowId: flow, purpose: 'faculty'
  }), 600);
  const params = {
    client_id: clientId, response_type: 'code', redirect_uri: googleOAuthCallbackUrl_(),
    scope: 'openid email', state: state, prompt: 'select_account', access_type: 'online'
  };
  return 'https://accounts.google.com/o/oauth2/v2/auth?' +
    Object.keys(params).map(key => encodeURIComponent(key) + '=' + encodeURIComponent(params[key])).join('&');
}

// Faculty membership is read from the live Faculty sheet on every request.
function isDepartmentFaculty_(email, departmentId) {
  const normalizedEmail = normalizeEmail_(email);
  const id = normalizeId_(departmentId);
  return getRows_('Faculty').some(row =>
    normalizeId_(row['Department ID']) === id &&
    normalizeEmail_(row['Faculty Email']) === normalizedEmail
  );
}
function requireFaculty_(ticket, departmentId) {
  const session = verifyStudentSessionToken_(ticket);
  const id = normalizeId_(departmentId);
  if (!id || session.departmentId !== id) throw new Error('This sign-in is not valid for this department.');
  requireDepartment_(id);
  if (!isDepartmentFaculty_(session.email, id)) throw new Error('Your faculty access to this department has been removed.');
  return session;
}
function getFacultyDepartmentData(ticket, departmentId) {
  const session = requireFaculty_(ticket, departmentId);
  const opportunities = getRows_('Internships')
    .filter(row => normalizeId_(row['Department ID']) === normalizeId_(departmentId))
    .map(row => ({
      id: String(row['Opportunity ID'] || ''),
      provider: String(row['Opportunity Provider'] || ''),
      location: String(row.Location || ''),
      startDate: formatDate_(row['Start Date']),
      duration: String(row.Duration || ''),
      durationUnit: String(row['Duration Unit'] || ''),
      internCount: String(row['Number of Interns'] || ''),
      housing: truth_(row['Housing Provided']),
      meals: truth_(row['Meals Provided']),
      car: String(row['Car Requirement'] || ''),
      compensation: truth_(row['Unpaid Internship']) ? 'Unpaid' :
        (row['Compensation Amount (USD)'] !== '' && row['Compensation Amount (USD)'] != null
          ? '
          ? '$' + Number(row['Compensation Amount (USD)']).toLocaleString('en-US', {maximumFractionDigits:2}) +
            ({hourly:'/hr',weekly:'/wk',lump_sum:'/total'}[String(row['Compensation Frequency'] || '').toLowerCase()] || '')
          : 'Not specified'),
      unpaid: truth_(row['Unpaid Internship']),
      compensationFrequency: String(row['Compensation Frequency'] || ''),
      compensationAmount: String(row['Compensation Amount (USD)'] || ''),
      overtimeAvailable: truth_(row['Overtime Available']),
      deadline: formatDate_(row['Application Deadline']),
      contactName: String(row['Provider Contact Name'] || ''),
      contactEmail: String(row['Provider Contact Email'] || ''),
      description: String(row['Internship Description'] || ''),
      documents: String(row['Supporting Documents'] || ''),
      reviewStatus: String(row['Faculty Review Status'] || 'Pending'),
      reviewNotes: String(row['Faculty Review Notes'] || ''),
      reviewedBy: String(row['Reviewed By'] || ''),
      reviewedAt: formatDate_(row['Reviewed At']),
      published: truth_(row['Publish to Students'])
    }));
  return {email:session.email, departmentId:normalizeId_(departmentId), opportunities:opportunities};
}
function updateFacultyReview(ticket, departmentId, opportunityId, decision, notes) {
  const session = requireFaculty_(ticket, departmentId);
  const status = String(decision || '');
  if (!['Pending','Approved','Declined'].includes(status)) throw new Error('Select a valid review decision.');
  const reviewNotes = String(notes || '').trim();
  if (reviewNotes.length > 4000) throw new Error('Review notes must be 4,000 characters or fewer.');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = db_().getSheetByName('Internships');
    const headers = headers_(sh);
    const rows = sh.getDataRange().getValues();
    const ix = Object.fromEntries(headers.map((header,index)=>[header,index]));
    let rowNo = 0;
    for (let i=1;i<rows.length;i++) {
      if (String(rows[i][ix['Opportunity ID']] || '') === String(opportunityId) &&
          normalizeId_(rows[i][ix['Department ID']]) === normalizeId_(departmentId)) { rowNo=i+1; break; }
    }
    if (!rowNo) throw new Error('This internship could not be found in your department.');
    sh.getRange(rowNo,ix['Faculty Review Status']+1).setValue(status);
    sh.getRange(rowNo,ix['Faculty Review Notes']+1).setValue(reviewNotes);
    sh.getRange(rowNo,ix['Reviewed By']+1).setValue(session.email);
    sh.getRange(rowNo,ix['Reviewed At']+1).setValue(new Date());
    // Approval is publication: approved opportunities immediately appear on the student portal.
    sh.getRange(rowNo,ix['Publish to Students']+1).setValue(status === 'Approved');
  } finally { lock.releaseLock(); }
  return getFacultyDepartmentData(ticket,departmentId);
}

// The original portal page polls this endpoint instead of relying on popup window.opener.
function getStudentOAuthResult(flowId) {
  const flow = String(flowId || '');
  if (!/^[A-Za-z0-9_-]{32,128}$/.test(flow)) return '';

  const cache = CacheService.getScriptCache();
  const key = 'nbss_oauth_result_' + flow;
  const ticket = cache.get(key);

  if (ticket) cache.remove(key);
  return ticket || '';
}

function getGoogleOAuthRedirectUri() {
  const redirectUri = googleOAuthCallbackUrl_();
  Logger.log('Authorized redirect URI: ' + redirectUri);
  return redirectUri;
}

// Exchange Google's authorization code, verify the NBSS account, and save the result for the original portal page.
function handleGoogleOAuthCallback_(request) {
  const params = request && request.parameter ? request.parameter : {};
  const state = String(params.state || '');

  if (!/^[a-f0-9]{64}$/.test(state)) {
    return oauthErrorPage_(
      'The Google sign-in response is invalid or has expired. Close this window and try again.'
    );
  }

  const cache = CacheService.getScriptCache();
  const stateValue = cache.get('nbss_oauth_state_' + state);
  cache.remove('nbss_oauth_state_' + state);

  let stateData;
  try {
    stateData = JSON.parse(stateValue || '');
  } catch (error) {
    stateData = null;
  }

  const purpose = String(stateData && stateData.purpose || 'student');
  const departmentId = normalizeId_(stateData && stateData.departmentId);
  const flowId = String(stateData && stateData.flowId || '');

  if (!departmentId || !['student','admin','faculty'].includes(purpose) || !/^[A-Za-z0-9_-]{32,128}$/.test(flowId)) {
    return oauthErrorPage_(
      'The Google sign-in request has expired or was already used. Close this window and try again.'
    );
  }

  if (params.error) {
    return oauthErrorPage_('Google sign-in was cancelled or denied: ' + params.error);
  }

  if (!params.code) {
    return oauthErrorPage_('Google did not return an authorization code. Close this window and try again.');
  }

  try {
    if (purpose === 'student' || purpose === 'faculty') requireDepartment_(departmentId);

    const properties = PropertiesService.getScriptProperties();
    const clientId = properties.getProperty('NBSS_GOOGLE_OAUTH_CLIENT_ID');
    const clientSecret = properties.getProperty('NBSS_GOOGLE_OAUTH_CLIENT_SECRET');
    const redirectUri = googleOAuthCallbackUrl_();

    const tokenResponse = UrlFetchApp.fetch('https://oauth2.googleapis.com/token', {
      method: 'post',
      contentType: 'application/x-www-form-urlencoded',
      payload: {
        code: String(params.code),
        client_id: clientId,
        client_secret: clientSecret,
        redirect_uri: redirectUri,
        grant_type: 'authorization_code'
      },
      muteHttpExceptions: true
    });

    const tokenStatus = tokenResponse.getResponseCode();
    const tokenData = JSON.parse(tokenResponse.getContentText() || '{}');
    if (tokenStatus !== 200 || !tokenData.access_token) {
      const reason = tokenData.error_description || tokenData.error || 'Google did not issue an access token.';
      throw new Error('Token exchange failed (' + tokenStatus + '): ' + reason);
    }

    const profileResponse = UrlFetchApp.fetch('https://openidconnect.googleapis.com/v1/userinfo', {
      headers: { Authorization: 'Bearer ' + tokenData.access_token },
      muteHttpExceptions: true
    });

    if (profileResponse.getResponseCode() !== 200) {
      throw new Error('Google could not verify the signed-in account (' + profileResponse.getResponseCode() + ').');
    }

    const profile = JSON.parse(profileResponse.getContentText() || '{}');
    const email = normalizeEmail_(profile.email);
    if (profile.email_verified !== true || !validEmail_(email) || !email.endsWith(STUDENT_EMAIL_DOMAIN)) {
      return oauthErrorPage_('Access is limited to verified @nbss.edu Google accounts. Close this window and try again.');
    }

    if (purpose === 'admin' && !isAdministrator_(email)) {
      return oauthErrorPage_('This Google account is not on the Department Management administrator list. Contact an existing administrator.');
    }
    if (purpose === 'faculty' && !isDepartmentFaculty_(email, departmentId)) {
      return oauthErrorPage_('This Google account is not assigned as faculty for this department. Contact your department administrator.');
    }
    const ticket = createStudentSessionToken_(email, departmentId);

    // Store the result briefly so the original portal can retrieve it even if
    // Google's cross-origin navigation has severed the popup's opener reference.
    cache.put('nbss_oauth_result_' + flowId, ticket, 300);

    return HtmlService.createHtmlOutput(
      '<!doctype html><html><head><meta charset="utf-8"><title>Sign-in complete</title></head>' +
      '<body style="font:16px/1.5 Arial,sans-serif;padding:24px">' +
      '<p>Google sign-in complete. This window will close automatically.</p>' +
      '<script>' +
      'window.setTimeout(function(){ window.top.close(); window.close(); }, 250);' +
      '</script>' +
      '</body></html>'
    );
  } catch (error) {
    return oauthErrorPage_(error && error.message ? error.message : String(error));
  }
}

function oauthErrorPage_(message) {
  return HtmlService.createHtmlOutput(
    '<!doctype html><html><head><meta charset="utf-8"><title>Sign-in error</title></head>' +
    '<body style="font:14px/1.5 Arial,sans-serif;padding:24px;max-width:760px;margin:auto">' +
    '<h2>Google sign-in could not be completed</h2>' +
    '<p>' + escapeHtml_(message) + '</p>' +
    '<p>Close this window and try signing in again. If the problem continues, send this message to the administrator.</p>' +
    '</body></html>'
  );
}

// Create a persistent, signed student session token.
function createStudentSessionToken_(email, departmentId) {
  const properties = PropertiesService.getScriptProperties();
  let secret = properties.getProperty('NBSS_STUDENT_SESSION_SECRET');
  if (!secret) {
    secret = Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid();
    properties.setProperty('NBSS_STUDENT_SESSION_SECRET', secret);
  }

  const now = Date.now();
  const expiresAt = now + 30 * 24 * 60 * 60 * 1000;
  const sessionId = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  const session = {
    sessionId: sessionId,
    email: normalizeEmail_(email),
    departmentId: normalizeId_(departmentId),
    expiresAt: expiresAt
  };

  properties.setProperty('NBSS_STUDENT_SESSION_' + sessionId, JSON.stringify({
    email: session.email,
    departmentId: session.departmentId,
    expiresAt: expiresAt
  }));

  // Prune expired records so the script-property store does not grow indefinitely.
  const all = properties.getProperties();
  Object.keys(all).forEach(key => {
    if (!key.startsWith('NBSS_STUDENT_SESSION_') || key === 'NBSS_STUDENT_SESSION_SECRET' || key === 'NBSS_STUDENT_SESSION_' + sessionId) return;
    try {
      const saved = JSON.parse(all[key]);
      if (!saved.expiresAt || Number(saved.expiresAt) <= now) properties.deleteProperty(key);
    } catch (error) {
      properties.deleteProperty(key);
    }
  });

  const payload = base64UrlEncode_(JSON.stringify(session));
  const signature = base64UrlEncode_(Utilities.computeHmacSha256Signature(payload, secret));
  return payload + '.' + signature;
}
function verifyStudentSessionToken_(token) {
  const value = String(token || '');
  const parts = value.split('.');
  if (parts.length !== 2 || !/^[A-Za-z0-9_-]+$/.test(parts[0]) || !/^[A-Za-z0-9_-]+$/.test(parts[1])) {
    throw new Error('Your sign-in has expired or could not be verified. Sign in again with your NBSS Google account.');
  }

  const properties = PropertiesService.getScriptProperties();
  const secret = properties.getProperty('NBSS_STUDENT_SESSION_SECRET');
  if (!secret) throw new Error('Student sign-in is not configured. Contact the administrator.');

  const expected = base64UrlEncode_(Utilities.computeHmacSha256Signature(parts[0], secret));
  if (parts[1] !== expected) throw new Error('Your sign-in is invalid. Sign in again with your NBSS Google account.');

  let session;
  try {
    session = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString('UTF-8'));
  } catch (error) {
    throw new Error('Your sign-in could not be verified. Sign in again with your NBSS Google account.');
  }

  if (!session.sessionId || !session.email || !session.departmentId ||
      !Number.isFinite(Number(session.expiresAt)) || Number(session.expiresAt) <= Date.now()) {
    throw new Error('Your saved student session has expired. Sign in again with your NBSS Google account.');
  }

  const savedValue = properties.getProperty('NBSS_STUDENT_SESSION_' + session.sessionId);
  if (!savedValue) throw new Error('Your student session has been signed out or revoked. Sign in again.');
  let saved;
  try { saved = JSON.parse(savedValue);
   } catch (error) { saved = null;
   }
  if (!saved || saved.email !== session.email || saved.departmentId !== session.departmentId ||
      Number(saved.expiresAt) !== Number(session.expiresAt) || Number(saved.expiresAt) <= Date.now()) {
    throw new Error('Your student session is no longer active. Sign in again.');
  }

  const email = normalizeEmail_(session.email);
  if (!validEmail_(email) || !email.endsWith(STUDENT_EMAIL_DOMAIN)) {
    throw new Error('Access is limited to verified @nbss.edu Google accounts.');
  }
  return session;
}

// Revoke the current signed-in session when a student signs out.
function revokeStudentSession(departmentId, authTicket) {
  const session = verifyStudentSessionToken_(authTicket);
  if (session.departmentId !== normalizeId_(departmentId)) {
    throw new Error('This sign-in is not valid for this department.');
  }
  PropertiesService.getScriptProperties().deleteProperty('NBSS_STUDENT_SESSION_' + session.sessionId);
  return true;
}
function base64UrlEncode_(value) {
  const bytes = typeof value === 'string'
    ? Utilities.newBlob(value, 'text/plain').getBytes()
    : value;

  return Utilities.base64EncodeWebSafe(bytes).replace(/=+$/g, '');
}

// Validate the sign-in ticket and return only published opportunities for this department.
function getStudentOpportunities(departmentId, authTicket) {
  const ticket = String(authTicket || '');
  const session = verifyStudentSessionToken_(ticket);

  if (!session) {
    throw new Error('Your sign-in has expired. Sign in again with your NBSS Google account.');
  }

  if (session.departmentId !== normalizeId_(departmentId)) {
    throw new Error('This sign-in is not valid for this department. Sign in again.');
  }

  const email = normalizeEmail_(session.email);
  if (!validEmail_(email) || !email.endsWith(STUDENT_EMAIL_DOMAIN)) {
    throw new Error('Access is limited to verified @nbss.edu Google accounts.');
  }
  const dept = requireDepartment_(departmentId);
  if (!truth_(dept['Public Listings Enabled'])) throw new Error('Student access is not enabled.');
  const showDocuments = truth_(dept['Show Supporting Documents to Students']);
  const opportunities = getRows_('Internships')
    .filter(r => normalizeId_(r['Department ID']) === normalizeId_(departmentId) && truth_(r['Publish to Students']))
    .map(r => ({
      id: String(r['Opportunity ID'] || ''),
      provider: String(r['Opportunity Provider'] || ''),
      location: String(r['Location'] || ''),
      startDate: formatDate_(r['Start Date']),
      duration: r['Duration'] || '',
      durationUnit: String(r['Duration Unit'] || ''),
      internCount: r['Number of Interns'] || '',
      overtimeAvailable: truth_(r['Overtime Available']),
      housing: truth_(r['Housing Provided']),
      meals: truth_(r['Meals Provided']),
      car: String(r['Car Requirement'] || ''),
      compensation: truth_(r['Unpaid Internship'])
        ? 'Unpaid'
        : (r['Compensation Amount (USD)'] !== '' && r['Compensation Amount (USD)'] != null
          ? '$' + Number(r['Compensation Amount (USD)']).toLocaleString('en-US', { maximumFractionDigits: 2 }) + ({
              hourly: '/hr',
              weekly: '/wk',
              lump_sum: '/total'
            }[String(r['Compensation Frequency'] || '').toLowerCase()] || '')
          : 'Not specified'),
      deadline: formatDate_(r['Application Deadline']),
      description: String(r['Internship Description'] || ''),
      contactName: String(r['Provider Contact Name'] || ''),
      contactEmail: String(r['Provider Contact Email'] || ''),
      documents: showDocuments ? ensureStudentDocumentAccess_(String(r['Supporting Documents'] || '')) : ''
    }));
  return {
    email: email,
    opportunities: opportunities
  };
}

// Grant view access to existing supporting documents only to accounts in the NBSS Workspace domain.
function ensureStudentDocumentAccess_(documentList) {
  const entries = String(documentList || '').split(/\r?\n/).filter(Boolean);
  entries.forEach(entry => {
    const match = entry.match(/https?:\/\/(?:drive|docs)\.google\.com\/[^\s]*?(?:\/d\/|[?&]id=)([A-Za-z0-9_-]+)/i);
    if (!match) throw new Error('A supporting document link is malformed. Contact the department.');
    try {
      DriveApp.getFileById(match[1]).setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (error) {
      throw new Error('A supporting document could not be shared with NBSS students. Contact the department administrator.');
    }
  });
  return entries.join('\n');
}

// Load an opportunity for the provider form's secure edit-link workflow.
function getOpportunityByToken_(departmentId, token) {
  const sh = db_().getSheetByName('Internships');
  const headers = headers_(sh);
  const tokenIndex = headers.indexOf('Edit Token');
  const departmentIndex = headers.indexOf('Department ID');
  const expiryIndex = headers.indexOf('Edit Token Expires At');
  const values = sh.getDataRange().getValues();
  let rowNumber = 0;
  let row = null;

  for (let i = 1;
   i < values.length;
   i++) {
    if (String(values[i][tokenIndex]) === String(token) &&
        normalizeId_(values[i][departmentIndex]) === normalizeId_(departmentId)) {
      rowNumber = i + 1;
      row = values[i];
      break;
    }
  }
  if (!row) return null;

  // Grandfather existing edit links for 90 days from their first successful use.
  let expiry = expiryIndex >= 0 ? row[expiryIndex] : null;
  if (!expiry) {
    expiry = new Date(Date.now() + 90 * 24 * 60 * 60 * 1000);
    if (expiryIndex >= 0) sh.getRange(rowNumber, expiryIndex + 1).setValue(expiry);
  } else if (!Number.isFinite(new Date(expiry).getTime()) || new Date(expiry).getTime() <= Date.now()) {
    return null;
  }

  const record = Object.fromEntries(headers.map((header, index) => [header, row[index]]));
  return {
    edit_token: token,
    provider: record['Opportunity Provider'],
    location: record.Location,
    start_date: formatDate_(record['Start Date']),
    duration: record.Duration,
    duration_unit: record['Duration Unit'],
    intern_count: record['Number of Interns'],
    housing_provided: truth_(record['Housing Provided']),
    meals_provided: truth_(record['Meals Provided']),
    car_requirement: record['Car Requirement'],
    compensation_frequency: record['Compensation Frequency'],
    compensation_amount: record['Compensation Amount (USD)'],
    unpaid: truth_(record['Unpaid Internship']),
    overtime_available: truth_(record['Overtime Available']),
    application_deadline: formatDate_(record['Application Deadline']),
    contact_name: record['Provider Contact Name'],
    contact_email: record['Provider Contact Email'],
    description: record['Internship Description'],
    supporting_documents: record['Supporting Documents']
  };
}
function getDepartment_(id) {
  const normalized = normalizeId_(id);

  // Empty IDs are never valid department identifiers and must not match
  // blank rows in the Departments sheet.
  if (!normalized) return null;

  const matches = getRows_('Departments').filter(department => {
    const departmentId = normalizeId_(department['Department ID']);
    return departmentId && departmentId === normalized;
  });
  if (matches.length > 1) {
    throw new Error('Duplicate department IDs were found for "' + normalized + '". An administrator must repair the Departments sheet.');
  }
  return matches[0] || null;
}
function requireDepartment_(id) {
  const department = getDepartment_(id);

  if (!department || !truth_(department.Active)) {
    throw new Error('This department portal is unavailable.');
  }

  return department;
}
function departmentSettings_(d) {
  const n = String(d['Department Name'] || 'Department');
  return {
    'School Name': 'North Bennet Street School',
    'Department Name': n,
    'Application Title': d['Application Title'] || n + ' Internship Opportunities',
    'Submission Page Intro': d['Submission Page Intro'] || 'Submit an internship opportunity for this department.',
    'Student Page Title': d['Student Page Title'] || n + ' Internship Opportunities',
    'Student Page Intro': d['Student Page Intro'] || 'Sign in with your NBSS Google account to browse published opportunities.',
    'Contact Email': d['Contact Email'] || ''
  };
}
// Return the department's supporting-document folder, creating and recording it if needed.
function departmentFolder_(d) {
  let id = String(d['Supporting Documents Folder ID'] || '');
  if (id) return DriveApp.getFolderById(id);
  const folder = DriveApp.createFolder('NBSS Internship Documents - ' + d['Department Name']);
  const sh = db_().getSheetByName('Departments');
  const rows = sh.getDataRange().getValues();
  const ix = rows[0].indexOf('Department ID');
  const fx = rows[0].indexOf('Supporting Documents Folder ID');
  for (let i = 1;
   i < rows.length;
   i++) {
    if (normalizeId_(rows[i][ix]) === normalizeId_(d['Department ID'])) {
      sh.getRange(i + 1, fx + 1).setValue(folder.getId());
      break;
    }
  }
  return folder;
}
// Open the configured central spreadsheet.
function db_() {
  const id = PropertiesService.getScriptProperties().getProperty(DB_PROPERTY);

  if (!id) {
    throw new Error(
      'The database is not initialized. Open the bound spreadsheet and run initializeCentralDatabase.'
    );
  }

  return SpreadsheetApp.openById(id);
}
// Read a database tab as an array of objects keyed by its header row.
function getRows_(name) {
  const sh = db_().getSheetByName(name);
  if (!sh) throw new Error('Missing database tab: ' + name);
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  const h = values[0];
  return values
    .slice(1)
    .filter(row => row.some(value => value !== '' && value !== null))
    .map(row =>
      Object.fromEntries(
        h.map((header, index) => {
          const value = row[index];

          // Apps Script cannot return Date objects through google.script.run.
          // Convert dates to strings before records are sent to the browser.
          return [
            header,
            value instanceof Date ? formatDate_(value) : value
          ];
        })
      )
    );
}
// Ensure a database tab exists and contains every required header.
function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  const existing = sh.getLastColumn() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0] : [];
  headers.forEach(h => {
    if (!existing.includes(h)) {
      sh.getRange(1, sh.getLastColumn() + 1).setValue(h);
      existing.push(h);
    }
  });
  if (sh.getLastRow() === 0) sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  sh.setFrozenRows(1);
  return sh;
}
function headers_(sh) {
  return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
}
// Ensure the initial administrator is the Google account that initializes the central spreadsheet.
function seedAdministrator_(ss) {
  const sh = ss.getSheetByName('Administrators');
  if (sh.getLastRow() > 1) return;
  const email = normalizeEmail_(Session.getEffectiveUser().getEmail());
  if (!validEmail_(email) || !email.endsWith(STUDENT_EMAIL_DOMAIN)) {
    throw new Error('Could not determine the initializing NBSS account. Add an @nbss.edu email to the Administrators sheet before using Department Management.');
  }
  sh.appendRow([email, new Date()]);
}

// Reject blank, malformed, or duplicate department identifiers before portal routing is refreshed.
function validateDepartments_(ss) {
  const sh = ss.getSheetByName('Departments');
  const headers = headers_(sh);
  const idIndex = headers.indexOf('Department ID');
  if (idIndex < 0) throw new Error('The Departments sheet is missing its Department ID column.');
  const values = sh.getDataRange().getValues();
  const seen = Object.create(null);
  const problems = [];

  for (let i = 1;
   i < values.length;
   i++) {
    const raw = String(values[i][idIndex] || '').trim();
    if (!raw) continue;
    const normalized = normalizeId_(raw);
    if (!/^[a-z0-9]+(?:-[a-z0-9]+)*$/.test(raw)) {
      problems.push('row ' + (i + 1) + ': "' + raw + '" is not a valid lowercase department ID');
      continue;
    }
    if (seen[normalized]) {
      problems.push('rows ' + seen[normalized] + ' and ' + (i + 1) + ': duplicate ID "' + normalized + '"');
    } else {
      seen[normalized] = i + 1;
    }
  }
  if (problems.length) {
    throw new Error('Repair the following Department ID problems before initializing: ' + problems.join('; '));
  }
}

// Apply a formula-based validation rule so spreadsheet edits cannot create duplicate or malformed IDs.
function applyDepartmentIdValidation_(sh) {
  const headers = headers_(sh);
  const idColumn = headers.indexOf('Department ID') + 1;
  if (idColumn < 1) throw new Error('The Departments sheet is missing its Department ID column.');
  const columnLetter = columnLetter_(idColumn);
  const cell = columnLetter + '2';
  const formula = '=AND(REGEXMATCH(' + cell + ',"^[a-z0-9]+(-[a-z0-9]+)*$"),COUNTIF($' +
    columnLetter + '$2:$' + columnLetter + ',' + cell + ')=1)';
  const rule = SpreadsheetApp.newDataValidation()
    .requireFormulaSatisfied(formula)
    .setAllowInvalid(false)
    .setHelpText('Use a unique lowercase ID containing letters, numbers, and single hyphens.')
    .build();
  sh.getRange(2, idColumn, Math.max(1, sh.getMaxRows() - 1), 1).setDataValidation(rule);
}

function columnLetter_(column) {
  let value = Number(column);
  let result = '';
  while (value > 0) {
    const remainder = (value - 1) % 26;
    result = String.fromCharCode(65 + remainder) + result;
    value = Math.floor((value - 1) / 26);
  }
  return result;
}

// Move removed files to trash only if they are in the owning department's document folder.
function trashRemovedDocuments_(department, entries) {
  const folderId = String(department['Supporting Documents Folder ID'] || '');
  if (!folderId) return entries.length;
  let failures = 0;

  entries.forEach(entry => {
    const match = String(entry).match(/https?:\/\/(?:drive|docs)\.google\.com\/[^\s]*?(?:\/d\/|[?&]id=)([A-Za-z0-9_-]+)/i);
    if (!match) {
      failures++;
      return;
    }
    try {
      const file = DriveApp.getFileById(match[1]);
      const parents = file.getParents();
      let belongsToDepartment = false;
      while (parents.hasNext()) {
        if (parents.next().getId() === folderId) {
          belongsToDepartment = true;
          break;
        }
      }
      if (!belongsToDepartment) {
        failures++;
        return;
      }
      file.setTrashed(true);
    } catch (error) {
      failures++;
      Logger.log('Could not trash removed supporting document: ' + error.message);
    }
  });
  return failures;
}

// Add the initial Piano Technology department, or normalize existing application titles.
function seedDepartment_(ss) {
  const sh = ss.getSheetByName('Departments');
  if (sh.getLastRow() > 1) {
    const headers = headers_(sh);
    const titleCol = headers.indexOf('Application Title') + 1;
    const rows = sh.getDataRange().getValues();
    for (let i = 1;
     i < rows.length;
     i++) {
      const current = String(rows[i][titleCol - 1] || '').trim();
      if (!current || current === 'Piano Technology Internship Opportunity' || /^update internship/i.test(current)) {
        sh.getRange(i + 1, titleCol).setValue('Submit an Internship Opportunity');
      }
    }
    return;
  }
  sh.appendRow(['piano-technology', 'Piano Technology', true, 'Submit an Internship Opportunity',
    'Submit an internship opportunity for Piano Technology students.', 'Piano Technology Internship Opportunities',
    'Sign in with your NBSS Google account to browse opportunities.', '', true, false, '', '', '']);
}
// Apply consistent header formatting and column sizing to database tabs.
function formatDatabase_(ss) {
  Object.keys(SHEETS).forEach(n => {
    const sh = ss.getSheetByName(n);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, sh.getLastColumn()).setFontWeight('bold').setWrap(true);
    sh.autoResizeColumns(1, Math.min(sh.getLastColumn(), 12));
  });
}
// Shared normalization, validation, serialization, and output-safety helpers.
function normalizeId_(value) {
  return String(value || '')
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9-]+/g, '-')
    .replace(/^-+|-+$/g, '');
}
function normalizeEmail_(value) {
  return String(value || '').trim().toLowerCase();
}
function validEmail_(v) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v);
}
function truth_(v) {
  return v === true || String(v).toLowerCase() === 'true' || String(v).toLowerCase() === 'yes' || String(v) === '1';
}
function safeCell_(v) {
  const s = String(v == null ? '' : v).trim();
  return /^[=+@-]/.test(s) ? "'" + s : s;
}
function json_(v) {
  return JSON.stringify(v).replace(/</g, '\\u003c').replace(/>/g, '\\u003e').replace(/&/g, '\\u0026');
}
function formatDate_(v) {
  if (!v) return '';
  const d = v instanceof Date ? v : new Date(v);
  return isNaN(d.getTime()) ? '' : Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}
function escapeHtml_(s) {
  // Escape characters that have special meaning in HTML.
  const entities = {
    '&': '&amp;',
    '<': '&lt;',
    '>': '&gt;',
    '"': '&quot;',
    "'": '&#39;'
  };

  return String(s || '').replace(/[&<>"']/g, character => entities[character]);
}
 + Number(row['Compensation Amount (USD)']).toLocaleString('en-US', {maximumFractionDigits:2}) +
            ({hourly:'/hr',weekly:'/wk',lump_sum:'/total'}[String(row['Compensation Frequency'] || '').toLowerCase()] || '')
          : 'Not specified'),
      unpaid: truth_(row['Unpaid Internship']),
      compensationFrequency: String(row['Compensation Frequency'] || ''),
      compensationAmount: String(row['Compensation Amount (USD)'] || ''),
      overtimeAvailable: truth_(row['Overtime Available']),
      deadline: formatDate_(row['Application Deadline']),
      contactName: String(row['Provider Contact Name'] || ''),
      contactEmail: String(row['Provider Contact Email'] || ''),
      description: String(row['Internship Description'] || ''),
      documents: String(row['Supporting Documents'] || ''),
      reviewStatus: String(row['Faculty Review Status'] || 'Pending'),
      reviewNotes: String(row['Faculty Review Notes'] || ''),
      reviewedBy: String(row['Reviewed By'] || ''),
      reviewedAt: formatDate_(row['Reviewed At']),
      published: truth_(row['Publish to Students'])
    }));
  return {email:session.email, departmentId:normalizeId_(departmentId), opportunities:opportunities};
}
function updateFacultyReview(ticket, departmentId, opportunityId, decision, notes) {
  const session = requireFaculty_(ticket, departmentId);
  const status = String(decision || '');
  if (!['Pending','Approved','Declined'].includes(status)) throw new Error('Select a valid review decision.');
  const reviewNotes = String(notes || '').trim();
  if (reviewNotes.length > 4000) throw new Error('Review notes must be 4,000 characters or fewer.');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = db_().getSheetByName('Internships');
    const headers = headers_(sh);
    const rows = sh.getDataRange().getValues();
    const ix = Object.fromEntries(headers.map((header,index)=>[header,index]));
    let rowNo = 0;
    for (let i=1;i<rows.length;i++) {
      if (String(rows[i][ix['Opportunity ID']] || '') === String(opportunityId) &&
          normalizeId_(rows[i][ix['Department ID']]) === normalizeId_(departmentId)) { rowNo=i+1; break; }
    }
    if (!rowNo) throw new Error('This internship could not be found in your department.');
    sh.getRange(rowNo,ix['Faculty Review Status']+1).setValue(status);
    sh.getRange(rowNo,ix['Faculty Review Notes']+1).setValue(reviewNotes);
    sh.getRange(rowNo,ix['Reviewed By']+1).setValue(session.email);
    sh.getRange(rowNo,ix['Reviewed At']+1).setValue(new Date());
    // Approval is publication: approved opportunities immediately appear on the student portal.
    sh.getRange(rowNo,ix['Publish to Students']+1).setValue(status === 'Approved');
  } finally { lock.releaseLock(); }
  return getFacultyDepartmentData(ticket,departmentId);
}

// The original portal page polls this endpoint instead of relying on popup window.opener.
function getStudentOAuthResult(flowId) {
  const flow = String(flowId || '');
  if (!/^[A-Za-z0-9_-]{32,128}$/.test(flow)) return '';

  const cache = CacheService.getScriptCache();
  const key = 'nbss_oauth_result_' + flow;
  const ticket = cache.get(key);

  if (ticket) cache.remove(key);
  return ticket || '';
}

function getGoogleOAuthRedirectUri() {
  const redirectUri = googleOAuthCallbackUrl_();
  Logger.log('Authorized redirect URI: ' + redirectUri);
  return redirectUri;
}

// Exchange Google's authorization code, verify the NBSS account, and save the result for the original portal page.
function handleGoogleOAuthCallback_(request) {
  const params = request && request.parameter ? request.parameter : {};
  const state = String(params.state || '');

  if (!/^[a-f0-9]{64}$/.test(state)) {
    return oauthErrorPage_(
      'The Google sign-in response is invalid or has expired. Close this window and try again.'
    );
  }

  const cache = CacheService.getScriptCache();
  const stateValue = cache.get('nbss_oauth_state_' + state);
  cache.remove('nbss_oauth_state_' + state);

  let stateData;
  try {
    stateData = JSON.parse(stateValue || '');
  } catch (error) {
    stateData = null;
  }

  const purpose = String(stateData && stateData.purpose || 'student');
  const departmentId = normalizeId_(stateData && stateData.departmentId);
  const flowId = String(stateData && stateData.flowId || '');

  if (!departmentId || !['student','admin'].includes(purpose) || !/^[A-Za-z0-9_-]{32,128}$/.test(flowId)) {
    return oauthErrorPage_(
      'The Google sign-in request has expired or was already used. Close this window and try again.'
    );
  }

  if (params.error) {
    return oauthErrorPage_('Google sign-in was cancelled or denied: ' + params.error);
  }

  if (!params.code) {
    return oauthErrorPage_('Google did not return an authorization code. Close this window and try again.');
  }

  try {
    if (purpose === 'student') requireDepartment_(departmentId);

    const properties = PropertiesService.getScriptProperties();
    const clientId = properties.getProperty('NBSS_GOOGLE_OAUTH_CLIENT_ID');
    const clientSecret = properties.getProperty('NBSS_GOOGLE_OAUTH_CLIENT_SECRET');
    const redirectUri = googleOAuthCallbackUrl_();

    const tokenResponse = UrlFetchApp.fetch('https://oauth2.googleapis.com/token', {
      method: 'post',
      contentType: 'application/x-www-form-urlencoded',
      payload: {
        code: String(params.code),
        client_id: clientId,
        client_secret: clientSecret,
        redirect_uri: redirectUri,
        grant_type: 'authorization_code'
      },
      muteHttpExceptions: true
    });

    const tokenStatus = tokenResponse.getResponseCode();
    const tokenData = JSON.parse(tokenResponse.getContentText() || '{}');
    if (tokenStatus !== 200 || !tokenData.access_token) {
      const reason = tokenData.error_description || tokenData.error || 'Google did not issue an access token.';
      throw new Error('Token exchange failed (' + tokenStatus + '): ' + reason);
    }

    const profileResponse = UrlFetchApp.fetch('https://openidconnect.googleapis.com/v1/userinfo', {
      headers: { Authorization: 'Bearer ' + tokenData.access_token },
      muteHttpExceptions: true
    });

    if (profileResponse.getResponseCode() !== 200) {
      throw new Error('Google could not verify the signed-in account (' + profileResponse.getResponseCode() + ').');
    }

    const profile = JSON.parse(profileResponse.getContentText() || '{}');
    const email = normalizeEmail_(profile.email);
    if (profile.email_verified !== true || !validEmail_(email) || !email.endsWith(STUDENT_EMAIL_DOMAIN)) {
      return oauthErrorPage_('Access is limited to verified @nbss.edu Google accounts. Close this window and try again.');
    }

    if (purpose === 'admin' && !isAdministrator_(email)) {
      return oauthErrorPage_('This Google account is not on the Department Management administrator list. Contact an existing administrator.');
    }
    const ticket = createStudentSessionToken_(email, departmentId);

    // Store the result briefly so the original portal can retrieve it even if
    // Google's cross-origin navigation has severed the popup's opener reference.
    cache.put('nbss_oauth_result_' + flowId, ticket, 300);

    return HtmlService.createHtmlOutput(
      '<!doctype html><html><head><meta charset="utf-8"><title>Sign-in complete</title></head>' +
      '<body style="font:16px/1.5 Arial,sans-serif;padding:24px">' +
      '<p>Google sign-in complete. This window will close automatically.</p>' +
      '<script>' +
      'window.setTimeout(function(){ window.top.close(); window.close(); }, 250);' +
      '</script>' +
      '</body></html>'
    );
  } catch (error) {
    return oauthErrorPage_(error && error.message ? error.message : String(error));
  }
}

function oauthErrorPage_(message) {
  return HtmlService.createHtmlOutput(
    '<!doctype html><html><head><meta charset="utf-8"><title>Sign-in error</title></head>' +
    '<body style="font:14px/1.5 Arial,sans-serif;padding:24px;max-width:760px;margin:auto">' +
    '<h2>Google sign-in could not be completed</h2>' +
    '<p>' + escapeHtml_(message) + '</p>' +
    '<p>Close this window and try signing in again. If the problem continues, send this message to the administrator.</p>' +
    '</body></html>'
  );
}

// Create a persistent, signed student session token.
function createStudentSessionToken_(email, departmentId) {
  const properties = PropertiesService.getScriptProperties();
  let secret = properties.getProperty('NBSS_STUDENT_SESSION_SECRET');
  if (!secret) {
    secret = Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid();
    properties.setProperty('NBSS_STUDENT_SESSION_SECRET', secret);
  }

  const now = Date.now();
  const expiresAt = now + 30 * 24 * 60 * 60 * 1000;
  const sessionId = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  const session = {
    sessionId: sessionId,
    email: normalizeEmail_(email),
    departmentId: normalizeId_(departmentId),
    expiresAt: expiresAt
  };

  properties.setProperty('NBSS_STUDENT_SESSION_' + sessionId, JSON.stringify({
    email: session.email,
    departmentId: session.departmentId,
    expiresAt: expiresAt
  }));

  // Prune expired records so the script-property store does not grow indefinitely.
  const all = properties.getProperties();
  Object.keys(all).forEach(key => {
    if (!key.startsWith('NBSS_STUDENT_SESSION_') || key === 'NBSS_STUDENT_SESSION_SECRET' || key === 'NBSS_STUDENT_SESSION_' + sessionId) return;
    try {
      const saved = JSON.parse(all[key]);
      if (!saved.expiresAt || Number(saved.expiresAt) <= now) properties.deleteProperty(key);
    } catch (error) {
      properties.deleteProperty(key);
    }
  });

  const payload = base64UrlEncode_(JSON.stringify(session));
  const signature = base64UrlEncode_(Utilities.computeHmacSha256Signature(payload, secret));
  return payload + '.' + signature;
}
function verifyStudentSessionToken_(token) {
  const value = String(token || '');
  const parts = value.split('.');
  if (parts.length !== 2 || !/^[A-Za-z0-9_-]+$/.test(parts[0]) || !/^[A-Za-z0-9_-]+$/.test(parts[1])) {
    throw new Error('Your sign-in has expired or could not be verified. Sign in again with your NBSS Google account.');
  }

  const properties = PropertiesService.getScriptProperties();
  const secret = properties.getProperty('NBSS_STUDENT_SESSION_SECRET');
  if (!secret) throw new Error('Student sign-in is not configured. Contact the administrator.');

  const expected = base64UrlEncode_(Utilities.computeHmacSha256Signature(parts[0], secret));
  if (parts[1] !== expected) throw new Error('Your sign-in is invalid. Sign in again with your NBSS Google account.');

  let session;
  try {
    session = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString('UTF-8'));
  } catch (error) {
    throw new Error('Your sign-in could not be verified. Sign in again with your NBSS Google account.');
  }

  if (!session.sessionId || !session.email || !session.departmentId ||
      !Number.isFinite(Number(session.expiresAt)) || Number(session.expiresAt) <= Date.now()) {
    throw new Error('Your saved student session has expired. Sign in again with your NBSS Google account.');
  }

  const savedValue = properties.getProperty('NBSS_STUDENT_SESSION_' + session.sessionId);
  if (!savedValue) throw new Error('Your student session has been signed out or revoked. Sign in again.');
  let saved;
  try { saved = JSON.parse(savedValue);
   } catch (error) { saved = null;
   }
  if (!saved || saved.email !== session.email || saved.departmentId !== session.departmentId ||
      Number(saved.expiresAt) !== Number(session.expiresAt) || Number(saved.expiresAt) <= Date.now()) {
    throw new Error('Your student session is no longer active. Sign in again.');
  }

  const email = normalizeEmail_(session.email);
  if (!validEmail_(email) || !email.endsWith(STUDENT_EMAIL_DOMAIN)) {
    throw new Error('Access is limited to verified @nbss.edu Google accounts.');
  }
  return session;
}

// Revoke the current signed-in session when a student signs out.
function revokeStudentSession(departmentId, authTicket) {
  const session = verifyStudentSessionToken_(authTicket);
  if (session.departmentId !== normalizeId_(departmentId)) {
    throw new Error('This sign-in is not valid for this department.');
  }
  PropertiesService.getScriptProperties().deleteProperty('NBSS_STUDENT_SESSION_' + session.sessionId);
  return true;
}
function base64UrlEncode_(value) {
  const bytes = typeof value === 'string'
    ? Utilities.newBlob(value, 'text/plain').getBytes()
    : value;

  return Utilities.base64EncodeWebSafe(bytes).replace(/=+$/g, '');
}

// Validate the sign-in ticket and return only published opportunities for this department.
function getStudentOpportunities(departmentId, authTicket) {
  const ticket = String(authTicket || '');
  const session = verifyStudentSessionToken_(ticket);

  if (!session) {
    throw new Error('Your sign-in has expired. Sign in again with your NBSS Google account.');
  }

  if (session.departmentId !== normalizeId_(departmentId)) {
    throw new Error('This sign-in is not valid for this department. Sign in again.');
  }

  const email = normalizeEmail_(session.email);
  if (!validEmail_(email) || !email.endsWith(STUDENT_EMAIL_DOMAIN)) {
    throw new Error('Access is limited to verified @nbss.edu Google accounts.');
  }
  const dept = requireDepartment_(departmentId);
  if (!truth_(dept['Public Listings Enabled'])) throw new Error('Student access is not enabled.');
  const showDocuments = truth_(dept['Show Supporting Documents to Students']);
  const opportunities = getRows_('Internships')
    .filter(r => normalizeId_(r['Department ID']) === normalizeId_(departmentId) && truth_(r['Publish to Students']))
    .map(r => ({
      id: String(r['Opportunity ID'] || ''),
      provider: String(r['Opportunity Provider'] || ''),
      location: String(r['Location'] || ''),
      startDate: formatDate_(r['Start Date']),
      duration: r['Duration'] || '',
      durationUnit: String(r['Duration Unit'] || ''),
      internCount: r['Number of Interns'] || '',
      overtimeAvailable: truth_(r['Overtime Available']),
      housing: truth_(r['Housing Provided']),
      meals: truth_(r['Meals Provided']),
      car: String(r['Car Requirement'] || ''),
      compensation: truth_(r['Unpaid Internship'])
        ? 'Unpaid'
        : (r['Compensation Amount (USD)'] !== '' && r['Compensation Amount (USD)'] != null
          ? '$' + Number(r['Compensation Amount (USD)']).toLocaleString('en-US', { maximumFractionDigits: 2 }) + ({
              hourly: '/hr',
              weekly: '/wk',
              lump_sum: '/total'
            }[String(r['Compensation Frequency'] || '').toLowerCase()] || '')
          : 'Not specified'),
      deadline: formatDate_(r['Application Deadline']),
      description: String(r['Internship Description'] || ''),
      contactName: String(r['Provider Contact Name'] || ''),
      contactEmail: String(r['Provider Contact Email'] || ''),
      documents: showDocuments ? ensureStudentDocumentAccess_(String(r['Supporting Documents'] || '')) : ''
    }));
  return {
    email: email,
    opportunities: opportunities
  };
}

// Grant view access to existing supporting documents only to accounts in the NBSS Workspace domain.
function ensureStudentDocumentAccess_(documentList) {
  const entries = String(documentList || '').split(/\r?\n/).filter(Boolean);
  entries.forEach(entry => {
    const match = entry.match(/https?:\/\/(?:drive|docs)\.google\.com\/[^\s]*?(?:\/d\/|[?&]id=)([A-Za-z0-9_-]+)/i);
    if (!match) throw new Error('A supporting document link is malformed. Contact the department.');
    try {
      DriveApp.getFileById(match[1]).setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (error) {
      throw new Error('A supporting document could not be shared with NBSS students. Contact the department administrator.');
    }
  });
  return entries.join('\n');
}

// Load an opportunity for the provider form's secure edit-link workflow.
function getOpportunityByToken_(departmentId, token) {
  const sh = db_().getSheetByName('Internships');
  const headers = headers_(sh);
  const tokenIndex = headers.indexOf('Edit Token');
  const departmentIndex = headers.indexOf('Department ID');
  const expiryIndex = headers.indexOf('Edit Token Expires At');
  const values = sh.getDataRange().getValues();
  let rowNumber = 0;
  let row = null;

  for (let i = 1;
   i < values.length;
   i++) {
    if (String(values[i][tokenIndex]) === String(token) &&
        normalizeId_(values[i][departmentIndex]) === normalizeId_(departmentId)) {
      rowNumber = i + 1;
      row = values[i];
      break;
    }
  }
  if (!row) return null;

  // Grandfather existing edit links for 90 days from their first successful use.
  let expiry = expiryIndex >= 0 ? row[expiryIndex] : null;
  if (!expiry) {
    expiry = new Date(Date.now() + 90 * 24 * 60 * 60 * 1000);
    if (expiryIndex >= 0) sh.getRange(rowNumber, expiryIndex + 1).setValue(expiry);
  } else if (!Number.isFinite(new Date(expiry).getTime()) || new Date(expiry).getTime() <= Date.now()) {
    return null;
  }

  const record = Object.fromEntries(headers.map((header, index) => [header, row[index]]));
  return {
    edit_token: token,
    provider: record['Opportunity Provider'],
    location: record.Location,
    start_date: formatDate_(record['Start Date']),
    duration: record.Duration,
    duration_unit: record['Duration Unit'],
    intern_count: record['Number of Interns'],
    housing_provided: truth_(record['Housing Provided']),
    meals_provided: truth_(record['Meals Provided']),
    car_requirement: record['Car Requirement'],
    compensation_frequency: record['Compensation Frequency'],
    compensation_amount: record['Compensation Amount (USD)'],
    unpaid: truth_(record['Unpaid Internship']),
    overtime_available: truth_(record['Overtime Available']),
    application_deadline: formatDate_(record['Application Deadline']),
    contact_name: record['Provider Contact Name'],
    contact_email: record['Provider Contact Email'],
    description: record['Internship Description'],
    supporting_documents: record['Supporting Documents']
  };
}
function getDepartment_(id) {
  const normalized = normalizeId_(id);

  // Empty IDs are never valid department identifiers and must not match
  // blank rows in the Departments sheet.
  if (!normalized) return null;

  const matches = getRows_('Departments').filter(department => {
    const departmentId = normalizeId_(department['Department ID']);
    return departmentId && departmentId === normalized;
  });
  if (matches.length > 1) {
    throw new Error('Duplicate department IDs were found for "' + normalized + '". An administrator must repair the Departments sheet.');
  }
  return matches[0] || null;
}
function requireDepartment_(id) {
  const department = getDepartment_(id);

  if (!department || !truth_(department.Active)) {
    throw new Error('This department portal is unavailable.');
  }

  return department;
}
function departmentSettings_(d) {
  const n = String(d['Department Name'] || 'Department');
  return {
    'School Name': 'North Bennet Street School',
    'Department Name': n,
    'Application Title': d['Application Title'] || n + ' Internship Opportunities',
    'Submission Page Intro': d['Submission Page Intro'] || 'Submit an internship opportunity for this department.',
    'Student Page Title': d['Student Page Title'] || n + ' Internship Opportunities',
    'Student Page Intro': d['Student Page Intro'] || 'Sign in with your NBSS Google account to browse published opportunities.',
    'Contact Email': d['Contact Email'] || ''
  };
}
// Return the department's supporting-document folder, creating and recording it if needed.
function departmentFolder_(d) {
  let id = String(d['Supporting Documents Folder ID'] || '');
  if (id) return DriveApp.getFolderById(id);
  const folder = DriveApp.createFolder('NBSS Internship Documents - ' + d['Department Name']);
  const sh = db_().getSheetByName('Departments');
  const rows = sh.getDataRange().getValues();
  const ix = rows[0].indexOf('Department ID');
  const fx = rows[0].indexOf('Supporting Documents Folder ID');
  for (let i = 1;
   i < rows.length;
   i++) {
    if (normalizeId_(rows[i][ix]) === normalizeId_(d['Department ID'])) {
      sh.getRange(i + 1, fx + 1).setValue(folder.getId());
      break;
    }
  }
  return folder;
}
// Open the configured central spreadsheet.
function db_() {
  const id = PropertiesService.getScriptProperties().getProperty(DB_PROPERTY);

  if (!id) {
    throw new Error(
      'The database is not initialized. Open the bound spreadsheet and run initializeCentralDatabase.'
    );
  }

  return SpreadsheetApp.openById(id);
}
// Read a database tab as an array of objects keyed by its header row.
function getRows_(name) {
  const sh = db_().getSheetByName(name);
  if (!sh) throw new Error('Missing database tab: ' + name);
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  const h = values[0];
  return values
    .slice(1)
    .filter(row => row.some(value => value !== '' && value !== null))
    .map(row =>
      Object.fromEntries(
        h.map((header, index) => {
          const value = row[index];

          // Apps Script cannot return Date objects through google.script.run.
          // Convert dates to strings before records are sent to the browser.
          return [
            header,
            value instanceof Date ? formatDate_(value) : value
          ];
        })
      )
    );
}
// Ensure a database tab exists and contains every required header.
function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  const existing = sh.getLastColumn() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0] : [];
  headers.forEach(h => {
    if (!existing.includes(h)) {
      sh.getRange(1, sh.getLastColumn() + 1).setValue(h);
      existing.push(h);
    }
  });
  if (sh.getLastRow() === 0) sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  sh.setFrozenRows(1);
  return sh;
}
function headers_(sh) {
  return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
}
// Ensure the initial administrator is the Google account that initializes the central spreadsheet.
function seedAdministrator_(ss) {
  const sh = ss.getSheetByName('Administrators');
  if (sh.getLastRow() > 1) return;
  const email = normalizeEmail_(Session.getEffectiveUser().getEmail());
  if (!validEmail_(email) || !email.endsWith(STUDENT_EMAIL_DOMAIN)) {
    throw new Error('Could not determine the initializing NBSS account. Add an @nbss.edu email to the Administrators sheet before using Department Management.');
  }
  sh.appendRow([email, new Date()]);
}

// Reject blank, malformed, or duplicate department identifiers before portal routing is refreshed.
function validateDepartments_(ss) {
  const sh = ss.getSheetByName('Departments');
  const headers = headers_(sh);
  const idIndex = headers.indexOf('Department ID');
  if (idIndex < 0) throw new Error('The Departments sheet is missing its Department ID column.');
  const values = sh.getDataRange().getValues();
  const seen = Object.create(null);
  const problems = [];

  for (let i = 1;
   i < values.length;
   i++) {
    const raw = String(values[i][idIndex] || '').trim();
    if (!raw) continue;
    const normalized = normalizeId_(raw);
    if (!/^[a-z0-9]+(?:-[a-z0-9]+)*$/.test(raw)) {
      problems.push('row ' + (i + 1) + ': "' + raw + '" is not a valid lowercase department ID');
      continue;
    }
    if (seen[normalized]) {
      problems.push('rows ' + seen[normalized] + ' and ' + (i + 1) + ': duplicate ID "' + normalized + '"');
    } else {
      seen[normalized] = i + 1;
    }
  }
  if (problems.length) {
    throw new Error('Repair the following Department ID problems before initializing: ' + problems.join('; '));
  }
}

// Apply a formula-based validation rule so spreadsheet edits cannot create duplicate or malformed IDs.
function applyDepartmentIdValidation_(sh) {
  const headers = headers_(sh);
  const idColumn = headers.indexOf('Department ID') + 1;
  if (idColumn < 1) throw new Error('The Departments sheet is missing its Department ID column.');
  const columnLetter = columnLetter_(idColumn);
  const cell = columnLetter + '2';
  const formula = '=AND(REGEXMATCH(' + cell + ',"^[a-z0-9]+(-[a-z0-9]+)*$"),COUNTIF($' +
    columnLetter + '$2:$' + columnLetter + ',' + cell + ')=1)';
  const rule = SpreadsheetApp.newDataValidation()
    .requireFormulaSatisfied(formula)
    .setAllowInvalid(false)
    .setHelpText('Use a unique lowercase ID containing letters, numbers, and single hyphens.')
    .build();
  sh.getRange(2, idColumn, Math.max(1, sh.getMaxRows() - 1), 1).setDataValidation(rule);
}

function columnLetter_(column) {
  let value = Number(column);
  let result = '';
  while (value > 0) {
    const remainder = (value - 1) % 26;
    result = String.fromCharCode(65 + remainder) + result;
    value = Math.floor((value - 1) / 26);
  }
  return result;
}

// Move removed files to trash only if they are in the owning department's document folder.
function trashRemovedDocuments_(department, entries) {
  const folderId = String(department['Supporting Documents Folder ID'] || '');
  if (!folderId) return entries.length;
  let failures = 0;

  entries.forEach(entry => {
    const match = String(entry).match(/https?:\/\/(?:drive|docs)\.google\.com\/[^\s]*?(?:\/d\/|[?&]id=)([A-Za-z0-9_-]+)/i);
    if (!match) {
      failures++;
      return;
    }
    try {
      const file = DriveApp.getFileById(match[1]);
      const parents = file.getParents();
      let belongsToDepartment = false;
      while (parents.hasNext()) {
        if (parents.next().getId() === folderId) {
          belongsToDepartment = true;
          break;
        }
      }
      if (!belongsToDepartment) {
        failures++;
        return;
      }
      file.setTrashed(true);
    } catch (error) {
      failures++;
      Logger.log('Could not trash removed supporting document: ' + error.message);
    }
  });
  return failures;
}

// Add the initial Piano Technology department, or normalize existing application titles.
function seedDepartment_(ss) {
  const sh = ss.getSheetByName('Departments');
  if (sh.getLastRow() > 1) {
    const headers = headers_(sh);
    const titleCol = headers.indexOf('Application Title') + 1;
    const rows = sh.getDataRange().getValues();
    for (let i = 1;
     i < rows.length;
     i++) {
      const current = String(rows[i][titleCol - 1] || '').trim();
      if (!current || current === 'Piano Technology Internship Opportunity' || /^update internship/i.test(current)) {
        sh.getRange(i + 1, titleCol).setValue('Submit an Internship Opportunity');
      }
    }
    return;
  }
  sh.appendRow(['piano-technology', 'Piano Technology', true, 'Submit an Internship Opportunity',
    'Submit an internship opportunity for Piano Technology students.', 'Piano Technology Internship Opportunities',
    'Sign in with your NBSS Google account to browse opportunities.', '', true, false, '', '', '']);
}
// Apply consistent header formatting and column sizing to database tabs.
function formatDatabase_(ss) {
  Object.keys(SHEETS).forEach(n => {
    const sh = ss.getSheetByName(n);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, sh.getLastColumn()).setFontWeight('bold').setWrap(true);
    sh.autoResizeColumns(1, Math.min(sh.getLastColumn(), 12));
  });
}
// Shared normalization, validation, serialization, and output-safety helpers.
function normalizeId_(value) {
  return String(value || '')
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9-]+/g, '-')
    .replace(/^-+|-+$/g, '');
}
function normalizeEmail_(value) {
  return String(value || '').trim().toLowerCase();
}
function validEmail_(v) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v);
}
function truth_(v) {
  return v === true || String(v).toLowerCase() === 'true' || String(v).toLowerCase() === 'yes' || String(v) === '1';
}
function safeCell_(v) {
  const s = String(v == null ? '' : v).trim();
  return /^[=+@-]/.test(s) ? "'" + s : s;
}
function json_(v) {
  return JSON.stringify(v).replace(/</g, '\\u003c').replace(/>/g, '\\u003e').replace(/&/g, '\\u0026');
}
function formatDate_(v) {
  if (!v) return '';
  const d = v instanceof Date ? v : new Date(v);
  return isNaN(d.getTime()) ? '' : Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}
function escapeHtml_(s) {
  // Escape characters that have special meaning in HTML.
  const entities = {
    '&': '&amp;',
    '<': '&lt;',
    '>': '&gt;',
    '"': '&quot;',
    "'": '&#39;'
  };

  return String(s || '').replace(/[&<>"']/g, character => entities[character]);
}
