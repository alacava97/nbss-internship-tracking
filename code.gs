// Script Properties used to locate the central database and deployed web app.
const DB_PROPERTY = 'NBSS_CENTRAL_SPREADSHEET_ID';
const WEB_APP_URL_PROPERTY = 'NBSS_WEB_APP_URL';
const STUDENT_EMAIL_DOMAIN = '@nbss.edu';
// Database tab names and their required column headers.
const SHEETS = {
  Departments: ['Department ID','Department Name','Active','Application Title','Submission Page Intro','Student Page Title','Student Page Intro','Contact Email','Public Listings Enabled','Show Supporting Documents to Students','Supporting Documents Folder ID','Provider Form URL','Student Portal URL'],
  Internships: ['Submitted At','Department ID','Opportunity ID','Opportunity Provider','Location','Start Date','Duration','Duration Unit','Number of Interns','Housing Provided','Meals Provided','Car Requirement','Compensation Frequency','Compensation Amount (USD)','Unpaid Internship','Overtime Available','Application Deadline','Provider Contact Name','Provider Contact Email','Internship Description','Supporting Documents','Edit Token','Edit Link','Publish to Students'],
};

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
  refreshDepartmentUrls_(ss);
  formatDatabase_(ss);
  SpreadsheetApp.getUi().alert('Central internship database is ready in "' + ss.getName() + '".');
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

// Route web requests to the OAuth callback, student portal, or provider submission form.
function doGet(e) {
  try {
    const p = e && e.parameter ? e.parameter : {};

    // OAuth returns to the deployed web app, which executes as its owner.
    // This avoids the Apps Script /usercallback endpoint, which requires
    // the visitor to authorize the Apps Script project itself.
    if (p.code || p.error) return handleGoogleOAuthCallback_(e);
    const id = normalizeId_(p.department || '');
    const dept = getDepartment_(id);
    if (!dept || !truth_(dept.Active)) {
      return HtmlService.createHtmlOutput(
        'This department portal is unavailable. Contact the department for the correct link.'
      );
    }
    const settings = departmentSettings_(dept);
    if (String(p.view || '').toLowerCase() === 'students') {
      if (!truth_(dept['Public Listings Enabled'])) {
        return HtmlService.createHtmlOutput(
          'Student access is not currently enabled for this department.'
        );
      }
      const t = HtmlService.createTemplateFromFile('students');
      t.departmentId = id;
      t.authTicket = String(p.authTicket || '');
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
  if (!sh || sh.getLastRow() < 2) return;
  const headers = headers_(sh);
  const idCol = headers.indexOf('Department ID') + 1;
  const providerCol = headers.indexOf('Provider Form URL') + 1;
  const studentCol = headers.indexOf('Student Portal URL') + 1;
  let base;
  try {
    base = webAppUrl_();
  } catch (err) {
    return;
  }
  for (let row = 2; row <= sh.getLastRow(); row++) {
    const id = normalizeId_(sh.getRange(row, idCol).getValue());
    if (!id) continue;
    const providerUrl =
      '"' + base + '?department="&ENCODEURL(A' + row + ')';
    const studentUrl =
      '"' + base + '?department="&ENCODEURL(A' + row + ')&"&view=students"';
    sh.getRange(row, providerCol).setFormula(
      '=HYPERLINK(' + providerUrl + ',' + providerUrl + ')'
    );
    sh.getRange(row, studentCol).setFormula(
      '=HYPERLINK(' + studentUrl + ',' + studentUrl + ')'
    );
  }
}

// Validate and save a new internship opportunity or update an existing one by edit token.
function saveInternshipOpportunity(departmentId, data) {
  const dept = requireDepartment_(departmentId);
  if (!data || typeof data !== 'object') throw new Error('No internship information was received.');
  const requiredFields = [
    'provider',
    'contact_name',
    'contact_email',
    'description',
    'location',
    'start_date',
    'duration',
    'duration_unit',
    'intern_count',
    'application_deadline',
    'car_requirement'
  ];

  requiredFields.forEach(field => {
    if (data[field] == null || String(data[field]).trim() === '') {
      throw new Error('Please complete all required fields.');
    }
  });
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(data.contact_email))) throw new Error('Enter a valid contact email.');
  if (!['days', 'weeks', 'months'].includes(String(data.duration_unit))) throw new Error('Select a valid internship duration unit.');
  if (!Number.isInteger(Number(data.duration)) || Number(data.duration) < 1) throw new Error('Enter a valid internship duration.');
  if (!Number.isInteger(Number(data.intern_count)) || Number(data.intern_count) < 1) throw new Error('Enter a valid number of interns.');
  if (!['not_required', 'recommended', 'required'].includes(String(data.car_requirement))) throw new Error('Select a valid car requirement.');
  if (!data.unpaid) {
    if (!['hourly', 'weekly', 'lump_sum'].includes(String(data.compensation_frequency))) throw new Error('Select a valid compensation period.');
    if (data.compensation_amount === '' || data.compensation_amount == null ||
        !Number.isFinite(Number(data.compensation_amount)) || Number(data.compensation_amount) < 0) {
      throw new Error('Enter a valid compensation amount or select Unpaid internship.');
    }
  }
  const sh = db_().getSheetByName('Internships');
  const headers = headers_(sh);
  const rows = sh.getDataRange().getValues();
  const ix = Object.fromEntries(
    headers.map((header, index) => [header, index])
  );
  const token = String(data.edit_token || '') || Utilities.getUuid();
  let rowNo = 0;
  if (data.edit_token) {
    for (let i=1;i<rows.length;i++) if (String(rows[i][ix['Edit Token']])===token && String(rows[i][ix['Department ID']])===normalizeId_(departmentId)) { rowNo=i+1; break; }
    if (!rowNo) throw new Error('This edit link is invalid or has expired.');
  }
  const old = rowNo ? rows[rowNo-1] : [];
  const priorDocs = String(old[ix['Supporting Documents']] || '')
    .split(/\r?\n/)
    .filter(Boolean);
  const removed = new Set(
    (data.remove_supporting_documents || []).map(String)
  );
  const docs = priorDocs.filter(document => !removed.has(document));
  const uploads = Array.isArray(data.supporting_documents) ? data.supporting_documents : [];
  if (!rowNo && !uploads.length) throw new Error('Attach at least one supporting document.');
  uploads.forEach(f => {
    if (!f || !f.name || !f.data) {
      throw new Error('A supporting document could not be read.');
    }
    const folder = departmentFolder_(dept);
    const blob = Utilities.newBlob(
      Utilities.base64Decode(f.data),
      f.mimeType || 'application/octet-stream',
      f.name
    );
    const file = folder.createFile(blob);
    docs.push(file.getName() + ': ' + file.getUrl());
  });
  const val = value => safeCell_(value);
  const date = value => {
    const v = value;
    const m = String(v || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!m) {
      throw new Error('Enter valid dates.');
    }
    const year = Number(m[1]);
    const month = Number(m[2]);
    const day = Number(m[3]);
    const parsed = new Date(year, month - 1, day, 12);
    if (parsed.getFullYear() !== year || parsed.getMonth() !== month - 1 || parsed.getDate() !== day) {
      throw new Error('Enter valid dates.');
    }
    return parsed;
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
  const output = headers.map(header => {
    if (Object.prototype.hasOwnProperty.call(record, header)) {
      return record[header];
    }

    if (header === 'Edit Link') return '';
    return rowNo ? old[ix[header]] : '';
  });
  if (rowNo) {
    sh.getRange(rowNo, 1, 1, headers.length).setValues([output]);
  } else {
    rowNo = sh.getLastRow() + 1;
    sh.getRange(rowNo, 1, 1, headers.length).setValues([output]);
  }
  const link = portalUrl_(departmentId, { token: token });
  sh.getRange(rowNo,ix['Edit Link']+1).setValue(link);
  return {
    success: true,
    message: data.edit_token
      ? 'Your changes have been saved.'
      : 'Your submission has been recorded.'
  };
}

// Create a Google OAuth authorization URL and cache a short-lived state value.
function getGoogleAuthorizationUrl(departmentId) {
  requireDepartment_(departmentId);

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
    normalizeId_(departmentId),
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

function getGoogleOAuthRedirectUri() {
  const redirectUri = googleOAuthCallbackUrl_();
  Logger.log('Authorized redirect URI: ' + redirectUri);
  return redirectUri;
}

// Exchange Google's authorization code, verify the NBSS account, and issue a portal ticket.
function handleGoogleOAuthCallback_(request) {
  const params = request && request.parameter ? request.parameter : {};
  const state = String(params.state || '');

  if (!/^[a-f0-9]{64}$/.test(state)) {
    return oauthErrorPage_(
      'The Google sign-in response is invalid or has expired. Close this window and try again.'
    );
  }

  const cache = CacheService.getScriptCache();
  const departmentId = normalizeId_(cache.get('nbss_oauth_state_' + state) || '');
  cache.remove('nbss_oauth_state_' + state);

  if (!departmentId) {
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
    requireDepartment_(departmentId);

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
      return oauthErrorPage_('Access is limited to verified @nbss.edu Google accounts. Close this window and sign in with your NBSS account.');
    }

    // Issue a signed session token that remains valid across page reloads.
    const ticket = createStudentSessionToken_(email, departmentId);

    const destination = portalUrl_(departmentId, {
      view: 'students',
      authTicket: ticket
    });

    return HtmlService.createHtmlOutput(
      '<!doctype html><html><head><meta charset="utf-8"><title>Sign-in complete</title></head>' +
      '<body style="font:16px/1.5 Arial,sans-serif;padding:24px">' +
      '<p>Google sign-in complete. Returning to the internship portal…</p>' +
      '<p id="fallback"><a href="' + escapeHtml_(destination) + '">Continue to the internship portal</a></p>' +
      '<script>' +
      'const message={type:"NBSS_OAUTH_COMPLETE",ticket:' + json_(ticket) + '};' +
      'const openerWindow=window.top.opener;' +
      'if(openerWindow){' +
      '  openerWindow.postMessage(message,"*");' +
      '  window.top.close();' +
      '}else{' +
      '  window.location.replace(' + json_(destination) + ');' +
      '}' +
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

  const session = {
    email: normalizeEmail_(email),
    departmentId: normalizeId_(departmentId),
    expiresAt: Date.now() + 30 * 24 * 60 * 60 * 1000
  };

  const payload = base64UrlEncode_(JSON.stringify(session));
  const signature = base64UrlEncode_(
    Utilities.computeHmacSha256Signature(payload, secret)
  );

  return payload + '.' + signature;
}

// Verify the token signature, expiry, and required session fields.
function verifyStudentSessionToken_(token) {
  const parts = String(token || '').split('.');
  if (parts.length !== 2 || !/^[A-Za-z0-9_-]+$/.test(parts[0]) ||
      !/^[A-Za-z0-9_-]+$/.test(parts[1])) {
    return null;
  }

  const secret = PropertiesService.getScriptProperties()
    .getProperty('NBSS_STUDENT_SESSION_SECRET');

  if (!secret) return null;

  const expectedSignature = base64UrlEncode_(
    Utilities.computeHmacSha256Signature(parts[0], secret)
  );

  if (parts[1] !== expectedSignature) return null;

  try {
    const session = JSON.parse(
      Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0]))
        .getDataAsString('UTF-8')
    );

    if (!session.email || !session.departmentId ||
        !Number.isFinite(Number(session.expiresAt)) ||
        Number(session.expiresAt) <= Date.now()) {
      return null;
    }

    return session;
  } catch (error) {
    return null;
  }
}

// Encode strings or byte arrays as unpadded URL-safe Base64.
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
      documents: showDocuments ? String(r['Supporting Documents'] || '') : ''
    }));
  return {
    email: email,
    opportunities: opportunities
  };
}

// Load an opportunity for the provider form's secure edit-link workflow.
function getOpportunityByToken_(departmentId, token) {
  const row = getRows_('Internships').find(record =>
    String(record['Edit Token']) === token &&
    normalizeId_(record['Department ID']) === normalizeId_(departmentId)
  );
  if (!row) return null;
  return {
    edit_token: token,
    provider: row['Opportunity Provider'],
    location: row.Location,
    start_date: formatDate_(row['Start Date']),
    duration: row.Duration,
    duration_unit: row['Duration Unit'],
    intern_count: row['Number of Interns'],
    housing_provided: truth_(row['Housing Provided']),
    meals_provided: truth_(row['Meals Provided']),
    car_requirement: row['Car Requirement'],
    compensation_frequency: row['Compensation Frequency'],
    compensation_amount: row['Compensation Amount (USD)'],
    unpaid: truth_(row['Unpaid Internship']),
    overtime_available: truth_(row['Overtime Available']),
    application_deadline: formatDate_(row['Application Deadline']),
    contact_name: row['Provider Contact Name'],
    contact_email: row['Provider Contact Email'],
    description: row['Internship Description'],
    supporting_documents: row['Supporting Documents']
  };
}

// Department lookup and validation helpers.
function getDepartment_(id) {
  return getRows_('Departments').find(department =>
    normalizeId_(department['Department ID']) === normalizeId_(id)
  ) || null;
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
    'Student Page Intro': d['Student Page Intro'] || 'Enter your NBSS email address to browse published opportunities.',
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
  for (let i = 1; i < rows.length; i++) {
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
// Add the initial Piano Technology department, or normalize existing application titles.
function seedDepartment_(ss) {
  const sh = ss.getSheetByName('Departments');
  if (sh.getLastRow() > 1) {
    const headers = headers_(sh);
    const titleCol = headers.indexOf('Application Title') + 1;
    const rows = sh.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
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
  return String(s || '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
}
// Load an opportunity for the provider form's secure edit-link workflow.
function getOpportunityByToken_(departmentId, token) {
  const row = getRows_('Internships').find(record =>
    String(record['Edit Token']) === token &&
    normalizeId_(record['Department ID']) === normalizeId_(departmentId)
  );
  if (!row) return null;
  return {
    edit_token: token,
    provider: row['Opportunity Provider'],
    location: row.Location,
    start_date: formatDate_(row['Start Date']),
    duration: row.Duration,
    duration_unit: row['Duration Unit'],
    intern_count: row['Number of Interns'],
    housing_provided: truth_(row['Housing Provided']),
    meals_provided: truth_(row['Meals Provided']),
    car_requirement: row['Car Requirement'],
    compensation_frequency: row['Compensation Frequency'],
    compensation_amount: row['Compensation Amount (USD)'],
    unpaid: truth_(row['Unpaid Internship']),
    overtime_available: truth_(row['Overtime Available']),
    application_deadline: formatDate_(row['Application Deadline']),
    contact_name: row['Provider Contact Name'],
    contact_email: row['Provider Contact Email'],
    description: row['Internship Description'],
    supporting_documents: row['Supporting Documents']
  };
}

// Department lookup and validation helpers.
function getDepartment_(id) {
  return getRows_('Departments').find(department =>
    normalizeId_(department['Department ID']) === normalizeId_(id)
  ) || null;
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
    'Student Page Intro': d['Student Page Intro'] || 'Enter your NBSS email address to browse published opportunities.',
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
  for (let i = 1; i < rows.length; i++) {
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
// Add the initial Piano Technology department, or normalize existing application titles.
function seedDepartment_(ss) {
  const sh = ss.getSheetByName('Departments');
  if (sh.getLastRow() > 1) {
    const headers = headers_(sh);
    const titleCol = headers.indexOf('Application Title') + 1;
    const rows = sh.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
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
  return String(s || '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
}
 + Number(r['Compensation Amount (USD)']).toLocaleString('en-US', { maximumFractionDigits: 2 }) + ({
              hourly: '/hr',
              weekly: '/wk',
              lump_sum: '/total'
            }[String(r['Compensation Frequency'] || '').toLowerCase()] || '')
          : 'Not specified'),
      overtime: truth_(r['Overtime Available']),
      deadline: formatDate_(r['Application Deadline']),
      description: String(r['Internship Description'] || ''),
      contactName: String(r['Provider Contact Name'] || ''),
      contactEmail: String(r['Provider Contact Email'] || ''),
      documents: showDocuments ? String(r['Supporting Documents'] || '') : ''
    }));
  return {
    email: email,
    opportunities: opportunities
  };
}

// Load an opportunity for the provider form's secure edit-link workflow.
function getOpportunityByToken_(departmentId, token) {
  const row = getRows_('Internships').find(record =>
    String(record['Edit Token']) === token &&
    normalizeId_(record['Department ID']) === normalizeId_(departmentId)
  );
  if (!row) return null;
  return {
    edit_token: token,
    provider: row['Opportunity Provider'],
    location: row.Location,
    start_date: formatDate_(row['Start Date']),
    duration: row.Duration,
    duration_unit: row['Duration Unit'],
    intern_count: row['Number of Interns'],
    housing_provided: truth_(row['Housing Provided']),
    meals_provided: truth_(row['Meals Provided']),
    car_requirement: row['Car Requirement'],
    compensation_frequency: row['Compensation Frequency'],
    compensation_amount: row['Compensation Amount (USD)'],
    unpaid: truth_(row['Unpaid Internship']),
    overtime_available: truth_(row['Overtime Available']),
    application_deadline: formatDate_(row['Application Deadline']),
    contact_name: row['Provider Contact Name'],
    contact_email: row['Provider Contact Email'],
    description: row['Internship Description'],
    supporting_documents: row['Supporting Documents']
  };
}

// Department lookup and validation helpers.
function getDepartment_(id) {
  return getRows_('Departments').find(department =>
    normalizeId_(department['Department ID']) === normalizeId_(id)
  ) || null;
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
    'Student Page Intro': d['Student Page Intro'] || 'Enter your NBSS email address to browse published opportunities.',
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
  for (let i = 1; i < rows.length; i++) {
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
// Add the initial Piano Technology department, or normalize existing application titles.
function seedDepartment_(ss) {
  const sh = ss.getSheetByName('Departments');
  if (sh.getLastRow() > 1) {
    const headers = headers_(sh);
    const titleCol = headers.indexOf('Application Title') + 1;
    const rows = sh.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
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
  return String(s || '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
}
 + Number(r['Compensation Amount (USD)']).toLocaleString('en-US', { maximumFractionDigits: 2 }) +
            ({
              hourly: '/hr',
              weekly: '/wk',
              lump_sum: '/total'
            }[String(r['Compensation Frequency'] || '').toLowerCase()] || '')
          : 'Not specified'),
      overtime: truth_(r['Overtime Available']),
      deadline: formatDate_(r['Application Deadline']),
      description: String(r['Internship Description'] || ''),
      contactName: String(r['Provider Contact Name'] || ''),
      contactEmail: String(r['Provider Contact Email'] || ''),
      documents: showDocuments ? String(r['Supporting Documents'] || '') : ''
    }));
  return {
    email: email,
    opportunities: opportunities
  };
}

// Load an opportunity for the provider form's secure edit-link workflow.
function getOpportunityByToken_(departmentId, token) {
  const row = getRows_('Internships').find(record =>
    String(record['Edit Token']) === token &&
    normalizeId_(record['Department ID']) === normalizeId_(departmentId)
  );
  if (!row) return null;
  return {
    edit_token: token,
    provider: row['Opportunity Provider'],
    location: row.Location,
    start_date: formatDate_(row['Start Date']),
    duration: row.Duration,
    duration_unit: row['Duration Unit'],
    intern_count: row['Number of Interns'],
    housing_provided: truth_(row['Housing Provided']),
    meals_provided: truth_(row['Meals Provided']),
    car_requirement: row['Car Requirement'],
    compensation_frequency: row['Compensation Frequency'],
    compensation_amount: row['Compensation Amount (USD)'],
    unpaid: truth_(row['Unpaid Internship']),
    overtime_available: truth_(row['Overtime Available']),
    application_deadline: formatDate_(row['Application Deadline']),
    contact_name: row['Provider Contact Name'],
    contact_email: row['Provider Contact Email'],
    description: row['Internship Description'],
    supporting_documents: row['Supporting Documents']
  };
}

// Department lookup and validation helpers.
function getDepartment_(id) {
  return getRows_('Departments').find(department =>
    normalizeId_(department['Department ID']) === normalizeId_(id)
  ) || null;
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
    'Student Page Intro': d['Student Page Intro'] || 'Enter your NBSS email address to browse published opportunities.',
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
  for (let i = 1; i < rows.length; i++) {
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
// Add the initial Piano Technology department, or normalize existing application titles.
function seedDepartment_(ss) {
  const sh = ss.getSheetByName('Departments');
  if (sh.getLastRow() > 1) {
    const headers = headers_(sh);
    const titleCol = headers.indexOf('Application Title') + 1;
    const rows = sh.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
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
  return String(s || '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
}
