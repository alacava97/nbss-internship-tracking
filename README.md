# NBSS Internship Tracker

A multi-department internship system built as one Google Apps Script web app bound to one central Google Spreadsheet.

## Architecture

- One new Google Spreadsheet is the database and administration workspace.
- One Apps Script project is bound to that spreadsheet (Extensions → Apps Script).
- One web app serves department-specific opportunity submission pages and student portals.

No Sheets add-on, Marketplace deployment, separate department spreadsheet, or separate department Apps Script project is used.

## Start from a new spreadsheet

1. Create a new blank Google Spreadsheet in the NBSS Google Workspace account that should own the database.
2. Open that spreadsheet and select Extensions → Apps Script. This creates the container-bound Apps Script project.
3. In the Apps Script editor, replace `Code.gs` with the repository's `code.gs` contents. Add HTML files named exactly `form`, `students`, and `admin`, and paste in `form.html`, `students.html`, and `admin.html`.
4. Replace the manifest in Project Settings with `appsscript.json` (enable "Show appsscript.json manifest file in editor" first).
5. Save, return to the spreadsheet, reload it, and choose Internship Tracker → Initialize / repair database. Approve the requested spreadsheet, Drive, and external-request permissions.
6. The initializer creates the database tabs, seeds Piano Technology as the first department, and adds the initializing NBSS account as the first Department Management administrator. Add other departments from Department Management.
7. Deploy → New deployment → Web app:
   - Execute as: Me (the spreadsheet owner/deployment owner).
   - Who has access: Anyone. Provider forms remain public; student listings are protected separately by Google OAuth.
8. In Apps Script → Project Settings → Script Properties, add `NBSS_GOOGLE_OAUTH_CLIENT_ID` and `NBSS_GOOGLE_OAUTH_CLIENT_SECRET` from a Google Cloud OAuth 2.0 client of type **Web application**. The client must belong to the Cloud project associated with this Apps Script project.
9. In Apps Script, run `getGoogleOAuthRedirectUri` and copy the exact URL printed in the execution log. Add that exact deployed web-app `/exec` URL to the OAuth client's **Authorized redirect URIs**. The OAuth callback and department portal links both use the canonical deployed `/exec` endpoint; do not register the Apps Script `/usercallback` URL for this implementation. The callback is handled by Apps Script's one-time state-token mechanism, and the popup returns the verified session ticket to the original portal window.
10. Return to the spreadsheet and run Internship Tracker → Initialize / repair database to populate the department URL columns. The full provider and student URLs are written directly into their respective cells as clickable links. If initialization occurs before deployment, it reports that the URLs could not be generated; deploy the web app and run the initializer again to populate them.

## Department configuration

Add one row to Departments per department. Use a unique URL-safe Department ID (lowercase letters, numbers, hyphens), Department Name, Active=TRUE, and Public Listings Enabled=TRUE. The remaining title, intro, and contact columns are optional. Do not rename headers.

Each department has:
- Provider form: `/exec?department=department-id`
- Provider edit link: generated after submission.
- Student portal: `/exec?department=department-id&view=students`

Administrators manage departments at the deployed web-app URL with `?view=admin`:
- Add and edit departments, enable or deactivate them, and manage faculty email assignments.
- Add or remove administrators. An administrator cannot revoke their own access, and the server prevents removing the final administrator.
- The Departments, Faculty, and Administrators tabs remain the underlying central records.
- Set `Publish to Students` to TRUE in the Internships tab to publish an internship.

## Tabs

- Departments: department configuration and Drive folder IDs.
- Faculty: department-to-faculty email assignments.
- Administrators: email addresses authorized to access Department Management.
- Internships: all provider-submitted opportunities.

## Security and deployment notes

The web app executes as its deployment owner, who must retain access to the spreadsheet and Drive. Student sign-in uses the OAuth 2.0 authorization-code flow with a one-time state value, exchanges the code server-side, and verifies the Google account through Google's user-info endpoint. Access is limited to accounts with a verified email ending in `@nbss.edu`. Anyone can submit a provider form without signing in. Provider edit links are bearer links: anyone possessing one can edit the associated opportunity until the link expires 90 days after its first use or creation. Keep edit links private.

Student and administrator sessions are signed, expire after 30 days, and are checked against a server-side active-session record. Department Management checks the current administrator list on every server request, so removing an administrator revokes their access immediately. The administrator list is initialized with the NBSS account that runs the spreadsheet initializer; administrators cannot remove their own address, and the server enforces a minimum of one administrator. Session credentials are stored in the browser's local storage and are never placed in portal URLs. Invalid sessions are cleared from local storage. Uploaded supporting documents are shared as view-only with the NBSS Workspace domain, not publicly. Provider uploads are validated on the server, limited to approved document formats, 10 MB per file, 20 MB total per submission, and 10 files per submission. The student portal displays published opportunities, number of interns, overtime availability, and provider contact information. Students contact providers and apply independently; the tracker does not collect applications or student records.
