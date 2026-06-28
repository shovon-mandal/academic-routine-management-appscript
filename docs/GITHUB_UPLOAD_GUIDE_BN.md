# GitHub Upload Guide — Bangla

## ১. GitHub repo তৈরি

GitHub-এ যান:

```text
https://github.com/new
```

Repository name দিন:

```text
academic-routine-management-appscript
```

Visibility: Public

README initialize করবেন না, কারণ এই package-এ README already আছে।

## ২. ZIP extract করুন

ZIP extract করার পর folder-এর ভিতরে ঢুকুন। Root structure হবে:

```text
README.md
routine-builder-full/
routine-viewer-protected-pdf/
docs/
sample-data/
screenshots/
.gitignore
LICENSE
```

## ৩. VS Code terminal command

Extracted project folder open করে terminal-এ দিন:

```bash
git init
git add .
git commit -m "Initial commit: academic routine management Apps Script"
git branch -M main
git remote add origin https://github.com/shovon-mandal/academic-routine-management-appscript.git
git push -u origin main
```

## ৪. যদি remote origin already exists error আসে

আগের মতো error এলে:

```bash
git remote -v
git remote remove origin
git remote add origin https://github.com/shovon-mandal/academic-routine-management-appscript.git
git push -u origin main
```

## ৫. যদি repository not found আসে

আগে GitHub-এ repo create হয়েছে কিনা check করুন। Repo link exactly এমন হতে হবে:

```text
https://github.com/shovon-mandal/academic-routine-management-appscript
```

## ৬. Upload-এর আগে privacy check

Terminal থেকে check করুন:

```bash
git status
git ls-files
```

এগুলো upload করবেন না:

```text
private routine xlsx files
real PDF exports
private Drive files
internal faculty workload data
student data
```

## ৭. GitHub README সুন্দর দেখানোর জন্য

Repo upload হওয়ার পর GitHub page open করে README check করুন। Screenshot চাইলে `screenshots/` folder-এ anonymized screenshot add করুন।
