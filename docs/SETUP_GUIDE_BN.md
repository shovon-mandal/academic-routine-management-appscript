# Academic Routine Management System — Bangla Setup Guide

এই guide দেখে আপনি Google Sheets + Apps Script routine management system GitHub-এ upload এবং Google Sheets-এ setup করতে পারবেন।

## ১. এই project কী করে?

এই system দিয়ে department/class routine management সহজ করা যায়। Main features:

- Course Offerings sheet থেকে section, teacher, course code retrieve করা
- Routine grid-এ dependent dropdown তৈরি করা
- Faculty অনুযায়ী individual routine বের করা
- Section অনুযায়ী individual routine বের করা
- Day shift এবং Evening shift handle করা
- Routine conflict highlight করা
- Faculty/section routine PDF download করা
- Protected Faculty/Section view তৈরি করা
- C5 change করলে routine auto refresh করার installable trigger
- Merged routine PDF download
- Web app based PDF download support

## ২. ZIP-এর ভিতরে কোন script কোন কাজে?

### Option A: Full Routine Builder

File:

```text
routine-builder-full/Code.gs
```

Use করবেন যখন আপনি main routine sheet-এ dropdown, course offering mapping, teacher/course selection, routine setup সব করতে চান।

### Option B: Protected Routine Viewer + PDF

File:

```text
routine-viewer-protected-pdf/Code.gs
```

Use করবেন যখন Faculty এবং Section sheet protected রাখতে চান, শুধু C5 editable রাখতে চান, routine refresh এবং PDF download দিতে চান।

## ৩. খুব গুরুত্বপূর্ণ

দুইটা `Code.gs` একই Apps Script project-এ একসাথে paste করবেন না। কারণ দুই script-এই একই ধরনের function আছে, যেমন `onOpen`, `generateTimeSlots`, `downloadCurrentSheetAsPDF` ইত্যাদি।

আলাদা আলাদা project হিসেবে use করুন অথবা manually merge করলে duplicate function rename করতে হবে।

## ৪. Google Sheet তৈরি

Google Sheets-এ নিচের sheet names রাখুন:

```text
CSE
Data
Faculty
Section
Course Offerings
```

Protected/PDF script-এর জন্য অতিরিক্ত sheet থাকতে পারে:

```text
Published-CSE
1st CSE
2nd CSE
Published-ECSE
```

## ৫. Apps Script setup

Google Sheet খুলুন:

```text
Extensions → Apps Script
```

তারপর:

1. Default code delete করুন।
2. `routine-builder-full/Code.gs` অথবা `routine-viewer-protected-pdf/Code.gs` থেকে code paste করুন।
3. Save করুন।
4. Google Sheet reload করুন।

Reload করার পর custom menu দেখাবে:

```text
💡 Custom Tools
```

অথবা

```text
💡 Routine Tools
```

## ৬. Routine Builder use করার নিয়ম

`routine-builder-full/Code.gs` use করলে menu থেকে:

```text
✅ Setup All Dropdowns
```

তারপর routine grid-এ section select করুন। Section select করলে teacher dropdown আসবে। Teacher select করলে course code dropdown আসবে।

## ৭. Faculty/Section routine বের করা

Faculty sheet-এ:

```text
C5 = Faculty name/code
```

Section sheet-এ:

```text
C5 = Section name
```

তারপর menu থেকে refresh করুন অথবা C5 edit করলে script auto run করবে, depending on selected script.

## ৮. Protected sheet setup

`routine-viewer-protected-pdf/Code.gs` use করলে menu থেকে:

```text
🔒 Protect Routine Sheets
```

এতে Faculty এবং Section sheet protected হবে, শুধু C5 editable থাকবে। Data sheet fully protected হবে।

## ৯. Installable trigger setup

Protected sheet auto-update করার জন্য menu থেকে run করুন:

```text
⚙️ Create Edit Trigger
```

Google authorization চাইলে allow করুন।

## ১০. PDF download

Current Faculty/Section routine PDF download করতে menu থেকে:

```text
🖨️ Download as PDF
```

Full/merged routine download করতে:

```text
📚 Download Merged Routine PDF
```

## ১১. GitHub-এ কী upload করবেন?

Upload করবেন:

```text
Code.gs
appsscript.json
README.md
docs/
sample-data/
screenshots/
```

Upload করবেন না:

```text
real routine spreadsheet
private Drive links
unpublished faculty workload
real student/faculty personal data
internal PDF files
```

## ১২. Screenshot add করার নিয়ম

GitHub repo-র `screenshots/` folder-এ screenshot add করতে পারেন। কিন্তু real names, IDs, unpublished routine, private links blur/remove করবেন।

## ১৩. CV-তে কীভাবে লিখবেন

```text
Academic Routine Management System using Google Sheets and Apps Script
Developed a Google Sheets and Apps Script-based routine management workflow to support departmental class routine preparation, course-offering based dropdown automation, faculty/section routine extraction, sheet protection, and PDF routine download.
```

## ১৪. Website-এ কীভাবে লিখবেন

```text
Designed and implemented an Apps Script-powered academic routine management system for departmental use, enabling course-offering based routine creation, faculty and section-wise routine retrieval, protected routine views, and downloadable PDF outputs.
```
