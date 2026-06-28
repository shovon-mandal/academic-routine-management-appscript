# Academic Routine Management System using Google Sheets and Apps Script

A Google Sheets and Google Apps Script-based academic routine management system designed for department-level class routine preparation, course-offering based dropdown automation, faculty/section routine extraction, protected routine-view sheets, and PDF routine download.

This project demonstrates how Google Sheets can be extended with Apps Script to support academic administration, teaching coordination, and student communication workflows.

## Project Context

In a university department, preparing and maintaining class routines manually can become time-consuming, especially when routine data must be coordinated across sections, courses, teachers, rooms, day/evening shifts, and individual faculty or section views. This system was developed to make routine preparation, retrieval, and distribution easier through automation.

## Main Features

### Routine Builder Script

Located in:

```text
routine-builder-full/Code.gs
```

Features:

- Course offering driven dropdown system
- Section → Teacher → Course Code dependent dropdown workflow
- Course usage filtering based on credit/class count rules
- Faculty routine extraction
- Section routine extraction
- Day and evening routine handling
- Conflict highlighting for overlapping slots
- Individual routine PDF download
- Custom Google Sheets menu

### Protected Faculty/Section Routine + PDF Script

Located in:

```text
routine-viewer-protected-pdf/Code.gs
```

Features:

- Fast faculty routine extraction
- Fast section routine extraction
- Protected Faculty and Section sheets
- Editable `C5` input cell only
- Installable edit trigger support
- Individual PDF download
- Merged routine PDF download
- Web app based PDF download support
- Android-friendly PDF download page

## Important Note

The two scripts are provided as **separate standalone Apps Script projects** because both contain overlapping function names such as `onOpen`, `generateTimeSlots`, and routine extraction helpers.

Do **not** paste both `Code.gs` files into the same Apps Script project at the same time unless you manually merge and rename duplicate functions.

## Recommended GitHub Repository Name

```text
academic-routine-management-appscript
```

## Suggested Repository Structure

```text
academic-routine-management-appscript/
  routine-builder-full/
    Code.gs
    appsscript.json
  routine-viewer-protected-pdf/
    Code.gs
    appsscript.json
  sample-data/
    course_offerings_sample.csv
    README.md
  screenshots/
    README.md
    .gitkeep
  docs/
    SETUP_GUIDE_BN.md
    GITHUB_UPLOAD_GUIDE_BN.md
    CV_AND_WEBSITE_TEXT.md
    SECURITY_AND_PRIVACY.md
    SHEET_STRUCTURE.md
  README.md
  .gitignore
  LICENSE
```

## Google Sheet Requirements

The scripts expect specific sheet names and ranges. You may modify the constants at the top of each `Code.gs` file if your spreadsheet uses different names.

Common sheet names used:

```text
CSE
Data
Faculty
Section
Course Offerings
Published-CSE
1st CSE
2nd CSE
Published-ECSE
```

Common ranges used:

```text
CSE dropdown grid: C7:AI125
Day data source: A5:AH125
Evening data source: A158:AI275
Faculty/Section output: A8:G
Faculty/Section input cell: C5
```

## Setup Summary

1. Create or open your Google Sheet routine workbook.
2. Create required sheets: `CSE`, `Data`, `Faculty`, `Section`, and `Course Offerings`.
3. Open `Extensions → Apps Script`.
4. Paste one script only:
   - routine builder: `routine-builder-full/Code.gs`, or
   - protected viewer/PDF portal: `routine-viewer-protected-pdf/Code.gs`.
5. Save the Apps Script project.
6. Reload the Google Sheet.
7. Use the custom menu to set up dropdowns, refresh routines, protect sheets, create triggers, and download PDFs.

Full Bangla setup instructions are available in:

```text
docs/SETUP_GUIDE_BN.md
docs/GITHUB_UPLOAD_GUIDE_BN.md
```

## Privacy and Security

This repository should contain code and anonymized samples only. Do not upload real routine files, real faculty workload data, unpublished internal documents, or private Drive links.

## Academic/Professional Value

This project shows practical experience in:

- Google Apps Script automation
- Spreadsheet-based workflow engineering
- Academic administration support
- Data-driven dropdown systems
- PDF export automation
- Trigger-based Google Workspace automation
- Teaching and student support operations

## Author

**Shovon Mandal**  
Lecturer, Department of Computer Science and Engineering  
Northern University of Business and Technology Khulna, Bangladesh
