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
7. In Apps Script → Project Settings → Script Properties, add `NBSS_GOOGLE_OAUTH_CLIENT_ID` with the OAuth 2.0 Web application client ID from the Google Cloud project connected to this Apps Script project. Add the Apps Script web app origin to the OAuth client's authorized JavaScript origins if required.\n8. Deploy → New deployment → Web app:
   - Execute as: Me (the spreadsheet owner/deployment owner).
   - Who has access: Anyone. The student page requires Google OAuth sign-in and verifies the ID token with Google, including the token audience, verified email, and `nbss.edu` hosted domain. Students must use their NBSS Google Workspace account. Provider forms are public.
9. Department provider and student portal links appear in the corresponding columns on each Departments row. Run Initialize / repair database after changing the deployment to refresh those links.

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

The web app executes as its deployment owner, who must retain access to the spreadsheet and Drive. The student page requires an entered email address ending in `@nbss.edu`, but this is a format check only: it does not verify ownership of the address or authenticate the visitor. Because the web app is public, this check is not a security boundary; anyone with the URL and the ability to call the web app can potentially retrieve published listings. Do not publish confidential information there. Anyone can submit a provider form; no account or NBSS email is required. Provider edit links are bearer links: anyone possessing one can edit the associated opportunity.

The student portal displays published opportunities and provider contact information. Students contact providers and apply independently; the tracker does not collect applications or student records.
