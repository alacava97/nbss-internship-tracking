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
3. In the Apps Script editor, replace `Code.gs` with the repository's `code.gs` contents. Add HTML files named exactly `form` and `students`, and paste in `form.html` and `students.html`.
4. Replace the manifest in Project Settings with `appsscript.json` (enable "Show appsscript.json manifest file in editor" first).
5. Save, return to the spreadsheet, reload it, and choose Internship Tracker → Initialize / repair database. Approve the requested spreadsheet, Drive, and external-request permissions.
6. The initializer creates the database tabs and seeds Piano Technology as the first department. Add other departments in the Departments tab.
7. Deploy → New deployment → Web app:
   - Execute as: Me (the spreadsheet owner/deployment owner).
   - Who has access: Anyone. Provider forms remain public; student listings are protected separately by Google OAuth.
8. In Apps Script → Project Settings → Script Properties, add `NBSS_GOOGLE_OAUTH_CLIENT_ID` and `NBSS_GOOGLE_OAUTH_CLIENT_SECRET` from a Google Cloud OAuth 2.0 client of type **Web application**. The client must belong to the Cloud project associated with this Apps Script project.
9. In Apps Script, run `getGoogleOAuthRedirectUri` and copy the exact URL printed in the execution log. Add that exact URL to the OAuth client's **Authorized redirect URIs**. This app always uses the standard `https://script.google.com/macros/s/DEPLOYMENT_ID/exec` URL format for portal links and its OAuth callback. If Apps Script returns a Workspace-scoped URL, the account-specific path segment is stripped before the URL is used. It does not use `/usercallback` or authorized JavaScript origins. The callback is detected from Google's `code` or `error` response parameters, and the popup returns the verified session ticket to the original portal window.
10. Return to the spreadsheet and run Internship Tracker → Initialize / repair database to populate the department URL columns. Run it again after creating a different deployment URL to refresh them.

## Department configuration

Add one row to Departments per department. Use a unique URL-safe Department ID (lowercase letters, numbers, hyphens), Department Name, Active=TRUE, and Public Listings Enabled=TRUE. The remaining title, intro, and contact columns are optional. Do not rename headers.

Each department has:
- Provider form: `/exec?department=department-id`
- Provider edit link: generated after submission.
- Student portal: `/exec?department=department-id&view=students`

Administrators manage listings directly in the central spreadsheet:
- Set `Publish to Students` to TRUE to publish an internship.
- Add or deactivate departments in Departments.

## Tabs

- Departments: department configuration and Drive folder IDs.
- Internships: all provider-submitted opportunities.

## Security and deployment notes

The web app executes as its deployment owner, who must retain access to the spreadsheet and Drive. Student sign-in uses the OAuth 2.0 authorization-code flow with a one-time state value, exchanges the code server-side, and verifies the Google account through Google's user-info endpoint. Access is limited to accounts with a verified email ending in `@nbss.edu`. Anyone can submit a provider form without signing in. Provider edit links are bearer links: anyone possessing one can edit the associated opportunity.

The student portal displays published opportunities and provider contact information. Students contact providers and apply independently; the tracker does not collect applications or student records.
