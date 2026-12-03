# NBSS Internship Tracker

A centrally maintained Google Apps Script application with a Google Sheets add-on and a public web application. Each department or program keeps its own spreadsheet and internship records.

## Architecture

- One Apps Script project contains the Sheets add-on and web application.
- The add-on initializes the spreadsheet currently open in Google Sheets.
- Each initialized spreadsheet has an `Internships` tab and a `Settings` tab.
- The central Apps Script project's Script Properties hold tracker-ID-to-spreadsheet-ID mappings. Internship records remain in the department spreadsheets.
- The web application uses `?tracker=...` to select the spreadsheet.
- Provider submission: `/exec?tracker=TRACKER_ID`
- Student listings: `/exec?tracker=TRACKER_ID&view=students`
- Provider edit links include the tracker ID and a random edit token.

## Spreadsheet tabs

### Internships

The add-on creates the required headers and preserves existing columns/data. `Publish to Students` is a checkbox column that controls whether a row appears on the student page. New submissions default to published. Existing rows are migrated to published when this column is first added; staff can uncheck it to hide an opportunity.

### Settings

Settings are ordinary key/value rows and are edited directly in Google Sheets. The two visibility settings are checkboxes. Current settings:

| Setting | Purpose |
| --- | --- |
| Department Name | Department or program label |
| School Name | School label displayed on public pages |
| Application Title | Provider form heading and browser title |
| Submission Page Intro | Introductory text on the provider form |
| Student Page Title | Student listings heading |
| Student Page Intro | Introductory text on student listings |
| Contact Email | Department contact configuration |
| Public Listings Enabled | Enables/disables the student listings page |
| Show Supporting Documents to Students | Controls whether document links appear on the student page |
| Supporting Documents Folder ID | System-managed Drive folder reference |

Do not rename the setting keys in column A. Edit their values in column B.

Supporting document links are hidden from students by default. If enabled, make sure the files themselves have appropriate Google Drive sharing permissions. The application does not automatically make uploaded documents public.

## Initial setup and deployment

The add-on and web app must be deployed from the same Apps Script project.

1. Create or open the central Apps Script project and add `code.gs`, `form.html`, and `students.html`. Enable **Show "appsscript.json" manifest file in editor** and add the repository's manifest.
2. In **Project Settings → Script Properties**, add:
   - `CENTRAL_APP_OWNER_EMAIL`: the Google account that owns the web app deployment and will execute web-app requests.
3. Deploy the web app:
   - **Execute as:** the deploying account.
   - **Who has access:** Anyone.
   - Use the deployed URL ending in `/exec`.
4. Deploy and publish the project as a Google Sheets Editor add-on. For NBSS-only distribution, use a private Google Workspace Marketplace listing or the school's approved internal distribution method.
5. Users install the add-on and select **Extensions → NBSS Internship Tracker → Create a new tracker spreadsheet**. They can also open an existing spreadsheet and choose **Initialize this spreadsheet**.
6. The add-on creates the tabs, registers the spreadsheet, and shares it with `CENTRAL_APP_OWNER_EMAIL` so the web app can read and write it.
7. Users edit the Settings tab directly. Use the add-on menu to retrieve the submission and student listing URLs.

The central deployment account must be permitted to access each tracker spreadsheet. If the account cannot be added as an editor by the add-on, share the spreadsheet with it manually.

## Existing Piano tracker migration

The legacy spreadsheet ID is retained in `LEGACY_SPREADSHEET_ID`.

After the central web app has been deployed and the owner account has access to that spreadsheet, run `migrateLegacyTracker` once from the Apps Script editor. This registers the existing Piano spreadsheet, renames the old `Internship Opportunities` tab to `Internships` when needed, adds missing columns and creates the Settings tab. It also sets a default tracker ID so the old root `/exec` URL continues to resolve to the Piano tracker. Newly provisioned trackers must use their explicit tracker URLs.

Review the generated Settings values before distributing the Piano links.

## Important operational notes

- The public web app runs as the central deployment account. That account therefore needs editor access to every registered spreadsheet and access to the Drive folder where uploaded documents are stored.
- The student page and provider form are public when the web app deployment is configured for anyone. Do not put private student or provider information in public-facing fields.
- The provider edit token is a bearer credential. Anyone with an edit URL can edit that opportunity; share edit links only with the intended provider.
- The `Publish to Students` column should be used to hide drafts or opportunities that are not ready for students.
- Uploaded files are stored in a department-specific folder created by the central deployment account. Document links are not shown to students unless the corresponding setting is enabled.
- Script Properties store one `TRACKER_<trackerId>` entry per spreadsheet. This avoids a single oversized registry property; Google Apps Script still imposes an overall Script Properties storage quota.
- Deploying a new web-app version updates the shared application for all tracker IDs. The add-on is distributed separately through its Marketplace deployment.
