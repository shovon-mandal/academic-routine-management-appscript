/*************************************************
 * FAST FACULTY + SECTION ROUTINE EXTRACTION + PDF
 * WITH SHEET PROTECTION
 *
 * Sheets:
 * - Data source sheet: Data
 * - Faculty output sheet: Faculty
 * - Section output sheet: Section
 *
 * User editable cells:
 * - Faculty!C5
 * - Section!C5
 *
 * Output:
 * - A8:G
 *************************************************/

/*************************************************
 * CONFIG
 *************************************************/

const DATA_SHEET_NAME = "Data";
const FACULTY_SHEET_NAME = "Faculty";
const SECTION_SHEET_NAME = "Section";

const OUTPUT_START_ROW = 8;
const OUTPUT_COLS = 7;

const DAY_DATA_RANGE = "A5:AH125";
const EVENING_DATA_RANGE = "A158:AI275";

/*************************************************
 * FIXED BLOCK DEFINITIONS
 *************************************************/

// Day shift
const DAY_BLOCKS = [
  // Morning block: room B, data C:T
  { roomIndex: 1, start: 2, end: 19, slotOffset: 0 },

  // Afternoon block: room U, data V:AG
  { roomIndex: 20, start: 21, end: 32, slotOffset: 6 }
];

// Evening shift
const EVE_BLOCKS = [
  // Evening first block: room B, data C:R
  { roomIndex: 1, start: 2, end: 17, slotOffset: 0 },

  // Evening second block: room U, data S:AH
  { roomIndex: 20, start: 18, end: 33, slotOffset: 5 }
];

/*************************************************
 * MENU
 *************************************************/

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("💡 Routine Tools")
    .addItem("♻️ Refresh Faculty Routine", "refreshFaculty")
    .addItem("♻️ Refresh Section Routine", "refreshSection")
    .addSeparator()
    .addItem("🖨️ Download as PDF", "downloadCurrentSheetAsPDF")
    .addItem("📚 Download Merged Routine PDF", "downloadMergedRoutinePDF")
    .addSeparator()
    .addItem("🔒 Protect Routine Sheets", "protectRoutineSheets")
    .addItem("⚙️ Create Edit Trigger", "createRoutineEditTrigger")
    .addToUi();
}

/*************************************************
 * SIMPLE ONEDIT
 *
 * Keep this empty because protected sheets need
 * installable trigger: routineEditTrigger(e)
 *************************************************/

function onEdit(e) {
  // Use installable trigger instead.
  // Run once: 💡 Routine Tools → ⚙️ Create Edit Trigger
}

/*************************************************
 * INSTALLABLE EDIT TRIGGER
 *************************************************/

function createRoutineEditTrigger() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();

  const triggers = ScriptApp.getProjectTriggers();

  triggers.forEach(function(trigger) {
    if (trigger.getHandlerFunction() === "routineEditTrigger") {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger("routineEditTrigger")
    .forSpreadsheet(ss)
    .onEdit()
    .create();

  ui.alert(
    "Trigger Created",
    "The edit trigger has been created successfully. Now C5 changes can update protected routine output.",
    ui.ButtonSet.OK
  );
}

function routineEditTrigger(e) {
  if (!e || !e.range) return;

  const range = e.range;

  // Ignore multi-cell paste/edit
  if (range.getNumRows() > 1 || range.getNumColumns() > 1) return;

  const sheet = range.getSheet();
  const sheetName = sheet.getName();
  const a1 = range.getA1Notation();

  if (sheetName === FACULTY_SHEET_NAME && a1 === "C5") {
    extractDataForTeacher(true);
    return;
  }

  if (sheetName === SECTION_SHEET_NAME && a1 === "C5") {
    extractDataForSection(true);
    return;
  }
}



/**************************************************************************************************
 * **************************************************************************************************
 * **************************************************************************************************
 * **************************************************************************************************
 * Whole PDF Making Functions Start
 *************************************************/
function downloadMergedRoutinePDF() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const publishedSheet = "Published-CSE";
  const firstSheet = "1st CSE";
  const secondSheet = "2nd CSE";
  const ecseSheet = "Published-ECSE";

  const rangeA1 = "A2:AF127";
  const ecseRange = "A2:AF125";

  const sheet = ss.getSheetByName(publishedSheet);

  const effectiveFrom = sheet.getRange("B4").getDisplayValue().trim();

  // ================= FILE NAMES =================
  const file1Name = `1. CSE -Spring 2026 - Class Routine Effective from ${effectiveFrom}.pdf`;
  const file2Name = `2. ${firstSheet}.pdf`;
  const file3Name = `3. ${secondSheet}.pdf`;
  const file4Name = `4. ECSE -Spring 2026 - Class Routine Effective from ${effectiveFrom}.pdf`;

  // ================= GET DRIVE LINKS FROM SHEET =================
  const linkA2 = sheet.getRange("AL2").getDisplayValue().trim();
  const linkA3 = sheet.getRange("AL3").getDisplayValue().trim();

  const fileIdA2 = extractDriveFileId_(linkA2);
  const fileIdA3 = extractDriveFileId_(linkA3);

  const pdfA2 = DriveApp.getFileById(fileIdA2).getBlob().getBytes();
  const pdfA3 = DriveApp.getFileById(fileIdA3).getBlob().getBytes();

  // ================= EXPORT SHEET PDFs =================
  const pdf1 = exportSheetRangeAsPDF_(ss, publishedSheet, rangeA1, true);
  const pdf2 = exportSheetRangeAsPDF_(ss, firstSheet, rangeA1, false);
  const pdf3 = exportSheetRangeAsPDF_(ss, secondSheet, rangeA1, false);
  const pdf4 = exportSheetRangeAsPDF_(ss, ecseSheet, ecseRange, false);

  // ================= FILE LIST =================
  const files = [
    { name: file1Name, bytes: pdf1 },
    { name: file2Name, bytes: pdf2 },
    { name: file3Name, bytes: pdf3 },
    { name: file4Name, bytes: pdf4 },
    { name: "5. Faculty List.pdf", bytes: pdfA2 },
    { name: "6. CR_ACR List.pdf", bytes: pdfA3 }
  ].map(f => ({
    name: f.name,
    base64: Utilities.base64Encode(f.bytes)
  }));

  const html = `
    <html>
      <body style="font-family:sans-serif;text-align:center;padding:30px;">
        <h3>Downloading 6 Routine PDFs...</h3>
        <p>Please wait while downloads start automatically.</p>

        <script>
          const files = ${JSON.stringify(files)};

          function downloadFile(file) {
            const bytes = atob(file.base64);
            const arr = new Uint8Array(bytes.length);

            for (let i = 0; i < bytes.length; i++) {
              arr[i] = bytes.charCodeAt(i);
            }

            const blob = new Blob([arr], { type: "application/pdf" });
            const url = URL.createObjectURL(blob);

            const a = document.createElement("a");
            a.href = url;
            a.download = file.name;
            document.body.appendChild(a);
            a.click();
          }

          files.forEach((file, i) => {
            setTimeout(() => downloadFile(file), i * 1200);
          });
        </script>
      </body>
    </html>
  `;

  SpreadsheetApp.getUi().showModalDialog(
    HtmlService.createHtmlOutput(html),
    "Downloading PDFs"
  );
}


//export sheet
function exportSheetRangeAsPDF_(ss, sheetName, rangeA1, landscape) {
  const sheet = ss.getSheetByName(sheetName);
  const gid = sheet.getSheetId();

  const portraitMode = sheetName === "Published-CSE"; 
  // ECSE + others → landscape automatically

  const url =
    ss.getUrl().replace(/edit$/, "") +
    "export?exportFormat=pdf" +
    `&gid=${gid}` +
    "&format=pdf" +
    `&range=${rangeA1}` +
    "&size=A4" +
    `&portrait=${portraitMode}` +
    "&fitw=true" +
    "&scale=4" +
    "&horizontal_alignment=CENTER" +
    "&vertical_alignment=MIDDLE" +
    "&sheetnames=false" +
    "&printtitle=false" +
    "&pagenumbers=false" +
    "&gridlines=false" +
    "&fzr=false" +
    "&top_margin=0.25" +
    "&bottom_margin=0.25" +
    "&left_margin=0.25" +
    "&right_margin=0.25";

  const response = UrlFetchApp.fetch(url, {
    headers: {
      Authorization: "Bearer " + ScriptApp.getOAuthToken()
    }
  });

  return response.getBlob().getBytes();
}


//helper for cr acr and faculty
function extractDriveFileId_(url) {
  if (!url) return "";

  const match = url.match(/[-\w]{25,}/);
  return match ? match[0] : "";
}

/**************************************************************************************************
 * **************************************************************************************************
 * **************************************************************************************************
 * Whole PDF Making Functions End
 *************************************************/





/*************************************************
 * MANUAL REFRESH FUNCTIONS
 *************************************************/

function refreshFaculty() {
  extractDataForTeacher(true);
}

function refreshSection() {
  extractDataForSection(true);
}

/*************************************************
 * PROTECT ROUTINE SHEETS
 *
 * Faculty sheet: only C5 editable
 * Section sheet: only C5 editable
 * Data sheet: fully protected
 *************************************************/

function protectRoutineSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();

  protectSheetWithEditableC5_(FACULTY_SHEET_NAME);
  protectSheetWithEditableC5_(SECTION_SHEET_NAME);
  protectFullSheet_(DATA_SHEET_NAME);

  ui.alert(
    "Protection Complete",
    "Faculty and Section sheets are protected. Users can edit only C5. Data sheet is fully protected.",
    ui.ButtonSet.OK
  );
}

function protectSheetWithEditableC5_(sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);

  if (!sheet) return;

  removeOldSheetProtections_(sheet);

  const protection = sheet.protect();
  protection.setDescription(`${sheetName} protected - only C5 is editable`);

  // Allow only C5 to be edited by users
  protection.setUnprotectedRanges([
    sheet.getRange("C5")
  ]);

  lockProtectionToOwner_(protection);
}

function protectFullSheet_(sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);

  if (!sheet) return;

  removeOldSheetProtections_(sheet);

  const protection = sheet.protect();
  protection.setDescription(`${sheetName} fully protected`);

  lockProtectionToOwner_(protection);
}

function removeOldSheetProtections_(sheet) {
  const protections = sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET);

  protections.forEach(function(protection) {
    if (protection.canEdit()) {
      protection.remove();
    }
  });
}

function lockProtectionToOwner_(protection) {
  const me = Session.getEffectiveUser();

  protection.addEditor(me);

  const editors = protection.getEditors();

  editors.forEach(function(editor) {
    if (editor.getEmail() !== me.getEmail()) {
      protection.removeEditor(editor);
    }
  });

  if (protection.canDomainEdit()) {
    protection.setDomainEdit(false);
  }
}

/*************************************************
 * FAST FACULTY / TEACHER EXTRACTION
 *************************************************/

function extractDataForTeacher(applyColor) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();

  const sourceSheet = ss.getSheetByName(DATA_SHEET_NAME);
  const targetSheet = ss.getSheetByName(FACULTY_SHEET_NAME);

  if (!sourceSheet) {
    ui.alert("Sheet Missing", `Sheet named "${DATA_SHEET_NAME}" was not found.`, ui.ButtonSet.OK);
    return;
  }

  if (!targetSheet) {
    ui.alert("Sheet Missing", `Sheet named "${FACULTY_SHEET_NAME}" was not found.`, ui.ButtonSet.OK);
    return;
  }

  const teacher = targetSheet.getRange("C5").getDisplayValue().trim();

  if (!teacher) {
    ui.alert("Missing Faculty", "Please enter/select a faculty name in C5.", ui.ButtonSet.OK);
    return;
  }

  const teacherKey = normalizeTeacherKey_(teacher);

  const dayData = sourceSheet.getRange(DAY_DATA_RANGE).getDisplayValues();
  const eveData = sourceSheet.getRange(EVENING_DATA_RANGE).getDisplayValues();

  const daySlots = generateTimeSlots();

  const dayOutput = extractTeacherFromRows_(
    dayData,
    teacherKey,
    daySlots,
    DAY_BLOCKS,
    false
  );

  const eveOutput = extractTeacherFromRows_(
    eveData,
    teacherKey,
    null,
    EVE_BLOCKS,
    true
  );

  clearRoutineOutputFast_(targetSheet);

  if (dayOutput.length === 0 && eveOutput.length === 0) {
    ui.alert(
      "No Routine Found",
      `No routine found for Faculty: ${teacher}`,
      ui.ButtonSet.OK
    );
    return;
  }

  renderRoutineFast_(dayOutput, eveOutput, targetSheet, applyColor);
}

/*************************************************
 * FAST SECTION EXTRACTION
 *************************************************/

function extractDataForSection(applyColor) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();

  const sourceSheet = ss.getSheetByName(DATA_SHEET_NAME);
  const targetSheet = ss.getSheetByName(SECTION_SHEET_NAME);

  if (!sourceSheet) {
    ui.alert("Sheet Missing", `Sheet named "${DATA_SHEET_NAME}" was not found.`, ui.ButtonSet.OK);
    return;
  }

  if (!targetSheet) {
    ui.alert("Sheet Missing", `Sheet named "${SECTION_SHEET_NAME}" was not found.`, ui.ButtonSet.OK);
    return;
  }

  const section = targetSheet.getRange("C5").getDisplayValue().trim();

  if (!section) {
    ui.alert("Missing Section", "Please enter/select a section in C5.", ui.ButtonSet.OK);
    return;
  }

  const sectionKey = normalize_(section);

  const dayData = sourceSheet.getRange(DAY_DATA_RANGE).getDisplayValues();
  const eveData = sourceSheet.getRange(EVENING_DATA_RANGE).getDisplayValues();

  const daySlots = generateTimeSlots();

  const dayOutput = extractSectionFromRows_(
    dayData,
    sectionKey,
    daySlots,
    DAY_BLOCKS,
    false
  );

  const eveOutput = extractSectionFromRows_(
    eveData,
    sectionKey,
    null,
    EVE_BLOCKS,
    true
  );

  clearRoutineOutputFast_(targetSheet);

  if (dayOutput.length === 0 && eveOutput.length === 0) {
    ui.alert(
      "No Routine Found",
      `No routine found for Section: ${section}`,
      ui.ButtonSet.OK
    );
    return;
  }

  renderRoutineFast_(dayOutput, eveOutput, targetSheet, applyColor);
}

/*************************************************
 * CORE FAST TEACHER EXTRACTOR
 *************************************************/

function extractTeacherFromRows_(data, teacherKey, fixedSlots, blocks, isEvening) {
  const output = [];
  let currentDay = "";

  for (let i = 0; i < data.length; i++) {
    const row = data[i];

    const foundDay = convertDayToFull(row[0]);
    if (foundDay) currentDay = foundDay;

    if (!currentDay) continue;

    const slots = isEvening
      ? generateEveningTimeSlots(currentDay)
      : fixedSlots;

    for (let b = 0; b < blocks.length; b++) {
      const block = blocks[b];
      const room = row[block.roomIndex];

      for (let j = block.start; j <= block.end && j + 2 < row.length; j += 3) {
        const section = row[j];
        const courseCode = row[j + 1];
        const teacherCell = row[j + 2];

        if (!teacherCell) continue;

        if (teacherCellMatchesFast_(teacherCell, teacherKey)) {
          const slotIndex = block.slotOffset + Math.floor((j - block.start) / 3);

          if (slotIndex >= slots.length) continue;

          output.push([
            0,
            currentDay,
            room,
            slots[slotIndex],
            section,
            courseCode,
            teacherCell
          ]);
        }
      }
    }
  }

  return output;
}

/*************************************************
 * CORE FAST SECTION EXTRACTOR
 *************************************************/

function extractSectionFromRows_(data, sectionKey, fixedSlots, blocks, isEvening) {
  const output = [];
  let currentDay = "";

  for (let i = 0; i < data.length; i++) {
    const row = data[i];

    const foundDay = convertDayToFull(row[0]);
    if (foundDay) currentDay = foundDay;

    if (!currentDay) continue;

    const slots = isEvening
      ? generateEveningTimeSlots(currentDay)
      : fixedSlots;

    for (let b = 0; b < blocks.length; b++) {
      const block = blocks[b];
      const room = row[block.roomIndex];

      for (let j = block.start; j <= block.end && j + 2 < row.length; j += 3) {
        const sectionCell = row[j];
        const courseCode = row[j + 1];
        const teacherCell = row[j + 2];

        if (!sectionCell) continue;

        if (sectionCellContainsFast_(sectionCell, sectionKey)) {
          const slotIndex = block.slotOffset + Math.floor((j - block.start) / 3);

          if (slotIndex >= slots.length) continue;

          output.push([
            0,
            currentDay,
            room,
            slots[slotIndex],
            sectionCell,
            courseCode,
            teacherCell
          ]);
        }
      }
    }
  }

  return output;
}

/*************************************************
 * FAST RENDERING WITH CONFLICT CHECKING
 *************************************************/

function renderRoutineFast_(dayData, eveData, sheet, applyColor) {
  sortFilteredData(dayData);
  sortFilteredData(eveData);

  const rows = [];
  const backgrounds = [];

  let serial = 1;

  if (dayData.length) {
    const dayBlock = buildRowsWithGapsAndConflictsFast_(dayData, serial, applyColor);
    rows.push(...dayBlock.rows);
    backgrounds.push(...dayBlock.backgrounds);
    serial = dayBlock.nextSerial;
  }

  if (eveData.length) {
    if (dayData.length) {
      rows.push(blankRow_());
      backgrounds.push(blankBg_());
    }

    rows.push(["", "", "", "EVENING", "", "", ""]);
    backgrounds.push(blankBg_());

    const eveBlock = buildRowsWithGapsAndConflictsFast_(eveData, serial, applyColor);
    rows.push(...eveBlock.rows);
    backgrounds.push(...eveBlock.backgrounds);
  }

  if (!rows.length) return;

  const outputRange = sheet.getRange(OUTPUT_START_ROW, 1, rows.length, OUTPUT_COLS);

  outputRange.setValues(rows);
  outputRange.setFontWeight("bold");

  if (applyColor) {
    outputRange.setBackgrounds(backgrounds);
  }

  SpreadsheetApp.flush();
}

function buildRowsWithGapsAndConflictsFast_(data, startSerial, applyColor) {
  const rows = [];
  const backgrounds = [];
  const conflictIndexes = {};

  let serial = startSerial;

  for (let i = 0; i < data.length; i++) {
    if (i > 0 && data[i][1] !== data[i - 1][1]) {
      rows.push(blankRow_());
      backgrounds.push(blankBg_());
    }

    data[i][0] = serial++;

    const currentRowIndex = rows.length;

    rows.push(data[i]);
    backgrounds.push(blankBg_());

    // Conflict checking: same day + same time slot
    if (
      applyColor &&
      i > 0 &&
      data[i][1] === data[i - 1][1] &&
      data[i][3] === data[i - 1][3]
    ) {
      conflictIndexes[currentRowIndex] = true;

      for (let p = currentRowIndex - 1; p >= 0; p--) {
        if (rows[p][0] !== "") {
          conflictIndexes[p] = true;
          break;
        }
      }
    }
  }

  if (applyColor) {
    const red = conflictBg_();

    Object.keys(conflictIndexes).forEach(function(index) {
      backgrounds[Number(index)] = red;
    });
  }

  return {
    rows,
    backgrounds,
    nextSerial: serial
  };
}

/*************************************************
 * FAST CLEAR OUTPUT
 *************************************************/

function clearRoutineOutputFast_(sheet) {
  const lastRow = Math.max(sheet.getLastRow(), 200);
  const numRows = lastRow - OUTPUT_START_ROW + 1;

  if (numRows <= 0) return;

  const range = sheet.getRange(OUTPUT_START_ROW, 1, numRows, OUTPUT_COLS);

  range.clearContent();
  range.setBackground(null);
  range.setFontWeight("normal");
}

/*************************************************
 * TIME SLOTS
 *************************************************/

function generateTimeSlots() {
  return [
    "08:30 AM - 09:40 AM",
    "09:40 AM - 10:50 AM",
    "10:50 AM - 12:00 PM",
    "12:00 PM - 01:10 PM",
    "00:00 AM - 00:00 AM",
    "00:00 AM - 00:00 AM",
    "02:10 PM - 03:20 PM",
    "03:20 PM - 04:30 PM",
    "04:30 PM - 05:40 PM",
    "00:00 AM - 00:00 AM"
  ];
}

function generateEveningTimeSlots(day) {
  const slots = [
    "00:00 AM - 00:00 AM",
    "08:30 AM - 10:00 AM",
    "10:00 AM - 11:30 AM",
    "11:30 AM - 01:00 PM",
    "00:00 AM - 00:00 AM",
    "00:00 AM - 00:00 AM",
    "02:30 PM - 04:00 PM",
    "04:00 PM - 05:30 PM",
    "05:30 PM - 07:00 PM",
    "00:00 AM - 00:00 AM"
  ];

  if (day === "Saturday" || day === "Thursday") {
    slots[6] = "02:10 PM - 03:40 PM";
    slots[7] = "03:40 PM - 05:10 PM";
    slots[8] = "05:10 PM - 06:40 PM";
  }

  return slots;
}

/*************************************************
 * PDF DOWNLOAD
 *************************************************/

function downloadCurrentSheetAsPDF() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheet = ss.getActiveSheet();

  const now = new Date();
  const timezone = Session.getScriptTimeZone();

  const dateStr = Utilities.formatDate(now, timezone, "dd-MMM-yyyy");
  const timeStr = Utilities.formatDate(now, timezone, "hh.mm a");
  const fullDateTimeStr = Utilities.formatDate(now, timezone, "dd-MMM-yyyy hh:mm a");

  const c5Value = sourceSheet.getRange("C5").getDisplayValue().trim() || "Routine";
  const fileName = `${c5Value}_Routine_Downloaded_on_${dateStr}_${timeStr}.pdf`;

  const lastRow = getLastNonEmptyRowInColumns_(sourceSheet, 1, OUTPUT_COLS);
  const sourceRange = sourceSheet.getRange(`A2:G${lastRow}`);

  const tempSheetName = `PDF_TEMP_${Date.now()}`;
  let tempSheet = null;

  try {
    tempSheet = ss.insertSheet(tempSheetName);

    copyColumnWidths_(sourceSheet, tempSheet, 1, OUTPUT_COLS);

    tempSheet.getRange("A1:G1")
      .merge()
      .setValue(`Downloaded at: ${fullDateTimeStr}`)
      .setFontWeight("bold")
      .setFontSize(10)
      .setHorizontalAlignment("center")
      .setVerticalAlignment("middle");

    tempSheet.setRowHeight(1, 28);

    sourceRange.copyTo(tempSheet.getRange("A3"), { contentsOnly: false });

    const copiedRows = sourceRange.getNumRows();
    const footerRow = copiedRows + 5;

    tempSheet.getRange(footerRow, 1, 1, OUTPUT_COLS)
      .merge()
      .setValue("This PDF is generated by Department of CSE, NUBTK ")
      //.setValue("Note: This routine is a draft version for checking purposes only. The updated/final routine will be published soon.")
      .setFontWeight("bold")
      .setFontSize(10)
      .setHorizontalAlignment("center")
      .setVerticalAlignment("middle");

    tempSheet.getRange(footerRow + 1, 1, 1, OUTPUT_COLS)
      .merge()
      .setValue("© CSE|NUBTK|Spring 2026")
      .setFontWeight("bold")
      .setFontSize(10)
      .setHorizontalAlignment("center")
      .setVerticalAlignment("middle");

    tempSheet.setRowHeight(footerRow, 24);
    tempSheet.setRowHeight(footerRow + 1, 24);
    tempSheet.setHiddenGridlines(true);

    SpreadsheetApp.flush();

    const url =
      ss.getUrl().replace(/edit$/, "") +
      "export?exportFormat=pdf&format=pdf" +
      `&gid=${tempSheet.getSheetId()}` +
      "&size=A4" +
      "&portrait=false" +
      "&scale=4" +
      "&fitw=true" +
      "&gridlines=false" +
      "&printtitle=false" +
      "&sheetnames=false" +
      "&fzr=false" +
      "&horizontal_alignment=CENTER" +
      "&vertical_alignment=TOP" +
      "&top_margin=0.50" +
      "&bottom_margin=0.50" +
      "&left_margin=0.50" +
      "&right_margin=0.50" +
      `&range=A1:G${footerRow + 1}`;

    const token = ScriptApp.getOAuthToken();

    const response = UrlFetchApp.fetch(url, {
      headers: {
        Authorization: "Bearer " + token
      },
      muteHttpExceptions: true
    });

    const base64Data = Utilities.base64Encode(response.getBlob().getBytes());
    const safeFileName = fileName.replace(/"/g, "'");

    const html = `
      <html>
        <body style="font-family:sans-serif;text-align:center;padding-top:30px;">
          <b style="font-size:16px;">Routine PDF Generated Successfully!</b><br><br>
          <span style="font-size:13px;">Your routine has been prepared. Please check your Downloads folder to access the file.</span>

          <script>
            const fileName = "${safeFileName}";
            const base64Data = "${base64Data}";

            const bytes = atob(base64Data);
            const arr = new Uint8Array(bytes.length);

            for (let i = 0; i < bytes.length; i++) {
              arr[i] = bytes.charCodeAt(i);
            }

            const blob = new Blob([arr], { type: "application/pdf" });
            const url = URL.createObjectURL(blob);

            const a = document.createElement("a");
            a.href = url;
            a.download = fileName;

            document.body.appendChild(a);
            a.click();

            setTimeout(() => google.script.host.close(), 1500);
          </script>
        </body>
      </html>
    `;

    SpreadsheetApp.getUi().showModalDialog(
      HtmlService.createHtmlOutput(html).setWidth(340).setHeight(170),
      "NUBTK CSE Routine System"
    );

  } catch (err) {
    SpreadsheetApp.getUi().alert("PDF Error: " + err.toString());

  } finally {
    if (tempSheet) {
      ss.deleteSheet(tempSheet);
    }
  }
}

/*************************************************
 * HELPER FUNCTIONS
 *************************************************/

function teacherCellMatchesFast_(cellValue, teacherKey) {
  if (!cellValue) return false;

  const text = cellValue.toString();

  // Single teacher
  if (text.indexOf("/") === -1) {
    return normalizeTeacherKey_(text) === teacherKey;
  }

  // Multiple teachers like ABC/DEF
  const parts = text.split("/");

  for (let i = 0; i < parts.length; i++) {
    if (normalizeTeacherKey_(parts[i]) === teacherKey) {
      return true;
    }
  }

  return false;
}

function sectionCellContainsFast_(cellValue, sectionKey) {
  if (!cellValue || !sectionKey) return false;

  const cellKey = normalize_(cellValue);

  // Supports cases like CSE-1A / CSE-1B or combined section text
  return cellKey.indexOf(sectionKey) !== -1;
}

function sortFilteredData(filteredData) {
  const dayOrder = {
    Saturday: 1,
    Sunday: 2,
    Monday: 3,
    Tuesday: 4,
    Wednesday: 5,
    Thursday: 6,
    Friday: 7
  };

  filteredData.sort(function(a, b) {
    const dayCompare = (dayOrder[a[1]] || 99) - (dayOrder[b[1]] || 99);

    if (dayCompare !== 0) return dayCompare;

    return parseStartTime_(a[3]) - parseStartTime_(b[3]);
  });
}

function parseStartTime_(slot) {
  if (!slot) return 999999;

  const start = slot.split(" - ")[0];
  const match = start.match(/(\d{1,2}):(\d{2})\s*(AM|PM)/i);

  if (!match) return 999999;

  let hour = Number(match[1]);
  const minute = Number(match[2]);
  const ampm = match[3].toUpperCase();

  if (ampm === "PM" && hour !== 12) hour += 12;
  if (ampm === "AM" && hour === 12) hour = 0;

  return hour * 60 + minute;
}

function convertDayToFull(day) {
  const daysMap = {
    Sat: "Saturday",
    Sun: "Sunday",
    Mon: "Monday",
    Tue: "Tuesday",
    Wed: "Wednesday",
    Thu: "Thursday",
    Fri: "Friday"
  };

  return daysMap[day] || day;
}

function normalize_(value) {
  return value
    ? value.toString().trim().toUpperCase()
    : "";
}

function normalizeTeacherKey_(value) {
  return value
    ? value.toString().trim().replace(/\s+/g, "").toLowerCase()
    : "";
}

function blankRow_() {
  return ["", "", "", "", "", "", ""];
}

function blankBg_() {
  return [null, null, null, null, null, null, null];
}

function conflictBg_() {
  return [
    "#f28b82",
    "#f28b82",
    "#f28b82",
    "#f28b82",
    "#f28b82",
    "#f28b82",
    "#f28b82"
  ];
}

function copyColumnWidths_(sourceSheet, targetSheet, startCol, numCols) {
  for (let c = 0; c < numCols; c++) {
    targetSheet.setColumnWidth(
      startCol + c,
      sourceSheet.getColumnWidth(startCol + c)
    );
  }
}

function getLastNonEmptyRowInColumns_(sheet, startCol, numCols) {
  const lastSheetRow = Math.max(sheet.getLastRow(), 1);
  const values = sheet.getRange(1, startCol, lastSheetRow, numCols).getDisplayValues();

  for (let i = values.length - 1; i >= 0; i--) {
    if (
      values[i].some(function(value) {
        return value !== "";
      })
    ) {
      return i + 1;
    }
  }

  return 1;
}


/*************************************************
 * WEB APP PDF DOWNLOAD
 * Use this for Google Sheets HYPERLINK on Android
 *************************************************/

function doGet(e) {
  const sheetName = e && e.parameter && e.parameter.sheet
    ? e.parameter.sheet
    : FACULTY_SHEET_NAME;

  return downloadRoutinePdfFromWebApp_(sheetName);
}

function downloadRoutinePdfFromWebApp_(sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);

  if (!sheet) {
    return HtmlService.createHtmlOutput(`
      <html>
        <body style="font-family:sans-serif;text-align:center;padding:30px;">
          <h3>Sheet not found</h3>
          <p>Please check the sheet name in the download link.</p>
        </body>
      </html>
    `);
  }

  const now = new Date();
  const timezone = Session.getScriptTimeZone();

  const dateStr = Utilities.formatDate(now, timezone, "dd-MMM-yyyy");
  const timeStr = Utilities.formatDate(now, timezone, "hh.mm a");
  const fullDateTimeStr = Utilities.formatDate(now, timezone, "dd-MMM-yyyy hh:mm a");

  const c5Value = sheet.getRange("C5").getDisplayValue().trim() || "Routine";
  const fileName = `${c5Value}_Routine_Downloaded_on_${dateStr}_${timeStr}.pdf`;

  const lastRow = getLastNonEmptyRowInColumns_(sheet, 1, OUTPUT_COLS);
  const sourceRange = sheet.getRange(`A2:G${lastRow}`);

  const tempSheetName = `PDF_TEMP_WEB_${Date.now()}`;
  let tempSheet = null;

  try {
    tempSheet = ss.insertSheet(tempSheetName);

    copyColumnWidths_(sheet, tempSheet, 1, OUTPUT_COLS);

    tempSheet.getRange("A1:G1")
      .merge()
      .setValue(`Downloaded at: ${fullDateTimeStr}`)
      .setFontWeight("bold")
      .setFontSize(10)
      .setHorizontalAlignment("center")
      .setVerticalAlignment("middle");

    tempSheet.setRowHeight(1, 28);

    sourceRange.copyTo(tempSheet.getRange("A3"), { contentsOnly: false });

    const copiedRows = sourceRange.getNumRows();
    const footerRow = copiedRows + 5;

    tempSheet.getRange(footerRow, 1, 1, OUTPUT_COLS)
      .merge()
      .setValue("This PDF is generated by Department of CSE, NUBTK")
      //.setValue("Note: This routine is a draft version for checking purposes only. The updated/final routine will be published soon.")
      .setFontWeight("bold")
      .setFontSize(10)
      .setHorizontalAlignment("center")
      .setVerticalAlignment("middle");

    tempSheet.getRange(footerRow + 1, 1, 1, OUTPUT_COLS)
      .merge()
      .setValue("© CSE|NUBTK|Spring 2026")
      .setFontWeight("bold")
      .setFontSize(10)
      .setHorizontalAlignment("center")
      .setVerticalAlignment("middle");

    tempSheet.setRowHeight(footerRow, 24);
    tempSheet.setRowHeight(footerRow + 1, 24);
    tempSheet.setHiddenGridlines(true);

    SpreadsheetApp.flush();

    const exportUrl =
      ss.getUrl().replace(/edit$/, "") +
      "export?exportFormat=pdf&format=pdf" +
      `&gid=${tempSheet.getSheetId()}` +
      "&size=A4" +
      "&portrait=false" +
      "&scale=4" +
      "&fitw=true" +
      "&gridlines=false" +
      "&printtitle=false" +
      "&sheetnames=false" +
      "&fzr=false" +
      "&horizontal_alignment=CENTER" +
      "&vertical_alignment=TOP" +
      "&top_margin=0.50" +
      "&bottom_margin=0.50" +
      "&left_margin=0.50" +
      "&right_margin=0.50" +
      `&range=A1:G${footerRow + 1}`;

    const token = ScriptApp.getOAuthToken();

    const response = UrlFetchApp.fetch(exportUrl, {
      headers: {
        Authorization: "Bearer " + token
      },
      muteHttpExceptions: true
    });

    const base64Data = Utilities.base64Encode(response.getBlob().getBytes());
    const safeFileName = fileName.replace(/"/g, "'");

    const html = `
      <html>
        <body style="font-family:Arial,sans-serif;text-align:center;padding:28px;">
          <h3 style="margin-bottom:8px;">Routine PDF Generated Successfully</h3>
          <p style="font-size:14px;margin-top:0;">
            Your routine is ready. Tap the button below to download the file.
          </p>

          <a id="downloadLink"
             download="${safeFileName}"
             style="display:inline-block;margin-top:12px;padding:12px 18px;background:#1a73e8;color:#ffffff;text-decoration:none;border-radius:6px;font-weight:bold;">
             Download Routine PDF
          </a>

          <p style="font-size:12px;color:#666;margin-top:18px;">
            If the download does not start automatically, tap the blue download button.
          </p>

          <script>
            const base64Data = "${base64Data}";
            const bytes = atob(base64Data);
            const arr = new Uint8Array(bytes.length);

            for (let i = 0; i < bytes.length; i++) {
              arr[i] = bytes.charCodeAt(i);
            }

            const blob = new Blob([arr], { type: "application/pdf" });
            const url = URL.createObjectURL(blob);

            const link = document.getElementById("downloadLink");
            link.href = url;

            setTimeout(function() {
              link.click();
            }, 800);
          </script>
        </body>
      </html>
    `;

    return HtmlService.createHtmlOutput(html)
      .setTitle("Routine PDF Download");

  } catch (err) {
    return HtmlService.createHtmlOutput(`
      <html>
        <body style="font-family:sans-serif;text-align:center;padding:30px;">
          <h3>PDF Generation Failed</h3>
          <p>${err.toString()}</p>
        </body>
      </html>
    `);

  } finally {
    if (tempSheet) {
      ss.deleteSheet(tempSheet);
    }
  }
}

/*************************************************
 * 🚀 NEW FEATURE: MASTER PDF MERGER
 * 5 PDFs → 1 FINAL ROUTINE PDF
 *************************************************/
