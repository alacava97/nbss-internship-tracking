# NBSS Internship Tracker

A multi-department internship system built as one Google Apps Script web app bound to one central Google Spreadsheet.

## Architecture

- One new Google Spreadsheet is the database and administration workspace.
- One Apps Script project is bound to that spreadsheet (Extensions → Apps Script).
- One web app serves department-specific opportunity submission pages and student portals.
- Students sign in using a one-time code sent to an `@nbss.edu` email address. No student ID or student directory is maintained; applications are associated with the verified email address.
- Applications and their statuses are stored centrally.

No Sheets add-on, Marketplace deployment, separate department spreadsheet, or separate department Apps Script project is used.

## Start from a new spreadsheet

1. Create a new blank Google Spreadsheet in the NBSS Google Workspace account that should own the database.
2. Open that spreadsheet and select Extensions → Apps Script. This creates the container-bound Apps Script project.
3. In the Apps Script editor, replace `Code.gs` with the repository's `code.gs` contents. Add HTML files named exactly `form` and `students`, and paste in `form.html` and `students.html`.
4. Replace the manifest in Project Settings with `appsscript.json` (enable "Show appsscript.json manifest file in editor" first).
5. Save, return to the spreadsheet, reload it, and choose Internship Tracker → Initialize / repair database. Approve the requested spreadsheet, Drive, and email permissions.
6. The initializer creates the database tabs and seeds Piano Technology as the first department. Add other departments in the Departments tab.
7. Deploy → New deployment → Web app:
   - Execute as: Me (the spreadsheet owner/deployment owner).
   - Who has access: Anyone. Student access is protected by emailed one-time codes; provider forms are public.
8. Copy the deployed URL ending in `/exec`. In the spreadsheet, choose Internship Tracker → Set deployed web app URL and paste it. Then choose Internship Tracker → Show department portal URLs. This saved URL is used for department links and provider edit links. If you create a new deployment version with a different URL, update it here.

## Department configuration

Add one row to Departments per department. Use a unique URL-safe Department ID (lowercase letters, numbers, hyphens), Department Name, Active=TRUE, and Public Listings Enabled=TRUE. The remaining title, intro, and contact columns are optional. Do not rename headers.

Each department has:
- Provider form: `/exec?department=department-id`
- Provider edit link: generated after submission.
- Student portal: `/exec?department=department-id&view=students`

Administrators manage publication and application status directly in the central spreadsheet:
- Set `Publish to Students` to TRUE to publish an internship.
- Update an application's `Status` and `Administrator Notes` in Applications.
- Add or deactivate departments in Departments.

## Tabs

- Departments: department configuration and Drive folder IDs.
- Internships: all provider-submitted opportunities.
- Applications: submissions and administrator-managed status/notes.
- LoginCodes: short-lived one-time sign-in codes (stored as hashes).

## Security and deployment notes

The web app executes as its deployment owner, who must retain access to the spreadsheet and Drive. Only addresses ending in `@nbss.edu` can request or verify student sign-in codes. One-time student codes expire after 10 minutes and are limited to five attempts. Anyone can submit a provider form; no account or NBSS email is required. Student sessions are held in Apps Script cache for up to six hours. Students can see only opportunities and applications for the department portal through which they signed in. Provider edit links are bearer links: anyone possessing one can edit the associated opportunity.

The student portal supports email-code sign-in, opportunity browsing, application submission, optional resume upload, and application status/administrator notes. Student applications are identified by the verified NBSS email address; no student ID records are created.
