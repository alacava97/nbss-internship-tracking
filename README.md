# NBSS Internship Tracker

A single Google Apps Script web application backed by one central Google Spreadsheet. Every department has its own submission form and student opportunity portal, while administrators manage all departments and records in one place.

## Architecture

- One standalone Apps Script project.
- One central spreadsheet (the existing Piano Technology tracker spreadsheet is reused).
- One shared web application with department-specific URLs.
- Department configuration and all opportunity records live in the central spreadsheet.
- No Google Sheets add-on, Marketplace listing, per-department spreadsheet, or per-department Apps Script project is required.

## Spreadsheet structure

| Tab | Purpose |
| --- | --- |
| Departments | Department IDs, names, active status, page titles, instructions, contact email, visibility settings, and document folder IDs |
| Internships | All department opportunities in one table, identified by Department ID |
| Students | Shared student directory structure, with each student associated with a department |
| Applications | Shared application-tracking structure, associated with departments, students, and opportunities |

### Managing departments

Administrators add and edit departments directly in the Departments tab. Each department needs a unique URL-safe ID, such as piano-technology or cabinetmaking.

Required columns are created automatically. For a new department, add a row with:
- Department ID: unique lowercase identifier using letters, numbers, and hyphens
- Department Name
- Active: checked
- Application Title
- Submission Page Intro
- Student Page Title
- Student Page Intro
- Contact Email
- Public Listings Enabled: checked when listings should be visible
- Show Supporting Documents to Students: unchecked unless document links are intentionally public
- Supporting Documents Folder ID: leave blank; the application creates this folder on first upload

Do not rename the column headers. Do not reuse a Department ID after deleting or renaming a department.

## Department URLs

Use the deployed web app URL ending in /exec.

- Provider submission: /exec?department=DEPARTMENT_ID
- Provider edit: generated automatically after submission; edit tokens are department-scoped.
- Student opportunity portal: /exec?department=DEPARTMENT_ID&view=students

The Piano Technology department uses piano-technology. The legacy tracker query parameter remains accepted for old links during transition.

## Setup and deployment

1. Open the existing Apps Script project associated with the internship tracker.
2. Replace code.gs, form.html, and students.html with the repository versions. Replace appsscript.json as well.
3. In Project Settings → Script Properties, set PUBLIC_WEB_APP_URL to the existing deployed web app URL ending in /exec. The code includes the previously configured URL as a fallback.
4. In the Apps Script editor, run initializeCentralDatabase once and authorize spreadsheet and Drive access. This reuses the existing Piano Technology spreadsheet, adds the central tabs, and assigns existing opportunity rows to Piano Technology. It does not delete existing opportunity data.
5. Deploy → Manage deployments → Edit the web app deployment, select a new version, and deploy.
   - Execute as: the account that owns the central spreadsheet and uploaded files.
   - Who has access: Anyone (the public submission form and public listings require this).
6. Test the Piano Technology submission and student URLs.
7. Add additional department rows to the Departments tab and distribute their department-specific URLs.

## Data and privacy

- All opportunities are stored in the single Internships tab. Do not create a separate spreadsheet for a department.
- New opportunities default to unpublished. Administrators check Publish to Students after review.
- Supporting documents are stored in a Drive folder per department. Links are hidden from students unless the department setting explicitly enables them.
- The public student page currently provides searchable/filterable opportunity listings. The Students and Applications tabs establish the shared data model for the next student-account/application workflow; student sign-in, application submission, and application-status views are not yet implemented in this version.
- The public form uses bearer edit tokens. Anyone with an edit link can edit that opportunity; share those links only with the intended provider.
- The web app executes as its deployment owner. That account must retain access to the central spreadsheet and Drive.

## Legacy migration

The existing Piano Technology spreadsheet is reused as the central spreadsheet. The setup function renames Internship Opportunities to Internships if necessary, adds missing columns, and assigns any existing unassigned opportunity rows to piano-technology. Existing records and document links are preserved.