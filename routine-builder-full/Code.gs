/*************************************************
 * SINGLE FULL FAST ROUTINE SCRIPT - NO CACHE
 *
 * Mapped from your previous working code to your current setup.
 *
 * Current sheet names:
 * - Main routine sheet: CSE
 * - Data source sheet: Data
 * - Faculty output sheet: Faculty
 * - Section output sheet: Section
 * - Offering sheet: Course Offerings
 *
 * Current ranges:
 * - CSE dropdown grid: C7:AI125
 * - Day data source: A5:AH125
 * - Evening data source: A158:AI275
 * - Output area: A8:G
 *
 * No CacheService used.
 * Full popup messages are used instead of corner toast messages.
 *************************************************/

/*************************************************
 * CONFIG
 ************************************************/

const CSE_SHEET_NAME = "CSE";
const DATA_SHEET_NAME = "Data";
const FACULTY_SHEET_NAME = "Faculty";
const SECTION_SHEET_NAME = "Section";
const OFFERING_SHEET_NAME = "Course Offerings";

const CSE_START_ROW = 7;
const CSE_END_ROW = 125;
const CSE_START_COL = 3;   // C
const CSE_END_COL = 35;    // AI
const CSE_TOTAL_BLOCKS = 11;

const OUTPUT_START_ROW = 8;
const OUTPUT_COLS = 7;

const DAY_DATA_RANGE = "A5:AH125";
const EVENING_DATA_RANGE = "A158:AI275";

/*************************************************
 * MENU
 ************************************************/

function onOpen() {
  SpreadsheetApp.getUi().createMenu("💡 Custom Tools")
    .addItem("🔄 Refresh Unselected Dropdowns", "refreshUnselectedDropdowns")
    .addItem("✅ Setup All Dropdowns", "setupDropdowns")
    .addItem("🔁 Refresh All Dropdowns Preserve Values", "refreshAllDropdownsPreserveValues")
    .addItem("♻️ Refresh Faculty/Section", "refreshFacultySection")
    .addItem("🖨️ Download as PDF", "downloadCurrentSheetAsPDF")
    .addToUi();
}

/*************************************************
 * FAST ONEDIT
 ************************************************/

function onEdit(e) {
  if (!e || !e.range) return;

  const range = e.range;

  // Do not run slow work for pasted/multi-cell edits.
  if (range.getNumRows() > 1 || range.getNumColumns() > 1) return;

  const sheet = range.getSheet();
  const sheetName = sheet.getName();
  const row = range.getRow();
  const col = range.getColumn();
  const a1 = range.getA1Notation();

  // Faculty and Section C5 triggers.
  if (sheetName === FACULTY_SHEET_NAME && a1 === "C5") {
    extractDataForTeacher(true);
    return;
  }

  if (sheetName === SECTION_SHEET_NAME && a1 === "C5") {
    extractDataForSection(true);
    return;
  }

  // CSE sheet dropdown area only.
  if (sheetName !== CSE_SHEET_NAME) return;
  if (row < CSE_START_ROW || row > CSE_END_ROW) return;
  if (col < CSE_START_COL || col > CSE_END_COL) return;

  const blockPosition = (col - CSE_START_COL) % 3;

  // Every 3 columns: Section | Course Code | Teacher
  // Example: I60 | J60 | K60
  // If I60 changes, set K60 dropdown.
  // If K60 changes, set J60 dropdown.
  // Course-code cell edit does nothing, so it feels fast.
  if (blockPosition !== 0 && blockPosition !== 2) return;

  handleCseDropdownEdit_(e, sheet, row, col, blockPosition);
}

/*************************************************
 * FAST CSE DROPDOWN LOGIC
 ************************************************/

function handleCseDropdownEdit_(e, sheet, row, col, blockPosition) {
  const ui = SpreadsheetApp.getUi();
  const offerings = getOfferingsData_();

  if (!offerings || offerings.length < 2) {
    ui.alert("Course Offerings Missing", "Course Offerings sheet is empty or not found.", ui.ButtonSet.OK);
    return;
  }

  const maps = buildOfferingMaps_(offerings);
  const editedValue = typeof e.value !== "undefined" ? e.value : e.range.getValue();

  /***********************
   * Section cell changed
   **********************/
  if (blockPosition === 0) {
    const section = normalize_(editedValue);
    const codeCell = sheet.getRange(row, col + 1);
    const teacherCell = sheet.getRange(row, col + 2);

    // Clear Course Code + Teacher together.
    sheet.getRange(row, col + 1, 1, 2)
      .clearContent()
      .clearDataValidations();

    if (!section) return;

    const teachers = maps.sectionTeacherMap[section] || [];

    if (teachers.length > 0) {
      teacherCell.setDataValidation(
        SpreadsheetApp.newDataValidation()
          .requireValueInList(teachers, true)
          .setAllowInvalid(false)
          .build()
      );
    } else {
      ui.alert(
        "No Teachers Found",
        `No teachers found for section: ${section}`,
        ui.ButtonSet.OK
      );
    }

    return;
  }

  /***********************
   * Teacher cell changed
   **********************/
  if (blockPosition === 2) {
    const sectionCell = sheet.getRange(row, col - 2);
    const codeCell = sheet.getRange(row, col - 1); // immediate previous cell

    const section = normalize_(sectionCell.getValue());
    const teacher = normalize_(editedValue);

    // Clear Course Code cell.
    codeCell.clearContent().clearDataValidations();

    if (!section || !teacher) return;

    const key = section + "|" + teacher;
    let courses = maps.teacherCourseMap[key] || [];

    if (!courses.length) {
      ui.alert(
        "No Course Codes Found",
        `No course codes found for ${teacher} in section ${section}.`,
        ui.ButtonSet.OK
      );
      return;
    }

    // Usage check runs only when Teacher/Faculty cell changes.
    courses = filterAvailableCourses_(sheet, section, courses, maps.creditMap, row, col);

    if (courses.length > 0) {
      codeCell.setDataValidation(
        SpreadsheetApp.newDataValidation()
          .requireValueInList(courses, true)
          .setAllowInvalid(false)
          .build()
      );
    } else {
      ui.alert(
        "No Course Codes Found",
        `No available course codes for ${teacher} in section ${section}.\n\nPossible reason: all allowed classes are already used.`,
        ui.ButtonSet.OK
      );
    }
  }
}

function getOfferingsData_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(OFFERING_SHEET_NAME);
  if (!sheet) return null;
  return sheet.getDataRange().getValues();
}

function buildOfferingMaps_(offerings) {
  // Course Offerings indexes, zero-based:
  // B = Course Code, D = Credit, E = Section, F = Teacher, H = EVE marker
  const codeIdx = 1;
  const creditIdx = 3;
  const sectionIdx = 4;
  const teacherIdx = 5;
  const eveIdx = 7;

  const sectionTeacherTemp = {};
  const teacherCourseTemp = {};
  const creditMap = {};

  for (let i = 1; i < offerings.length; i++) {
    const row = offerings[i];

    // Preserve old working rule: skip EVE rows in CSE day dropdown.
    if (normalize_(row[eveIdx]) === "EVE") continue;

    const section = normalize_(row[sectionIdx]);
    const teacher = normalize_(row[teacherIdx]);
    const code = stringKey_(row[codeIdx]);
    const credit = Number(row[creditIdx]) || 1;

    if (!section || !teacher || !code) continue;

    if (!sectionTeacherTemp[section]) sectionTeacherTemp[section] = {};
    sectionTeacherTemp[section][teacher] = true;

    const key = section + "|" + teacher;
    if (!teacherCourseTemp[key]) teacherCourseTemp[key] = {};
    teacherCourseTemp[key][code] = true;

    creditMap[code] = credit;
  }

  const sectionTeacherMap = {};
  const teacherCourseMap = {};

  Object.keys(sectionTeacherTemp).forEach(function(section) {
    sectionTeacherMap[section] = Object.keys(sectionTeacherTemp[section]).sort();
  });

  Object.keys(teacherCourseTemp).forEach(function(key) {
    teacherCourseMap[key] = Object.keys(teacherCourseTemp[key]).sort();
  });

  return {
    sectionTeacherMap: sectionTeacherMap,
    teacherCourseMap: teacherCourseMap,
    creditMap: creditMap,
    sections: Object.keys(sectionTeacherMap).sort()
  };
}

function filterAvailableCourses_(sheet, section, courses, creditMap, editedRow, editedTeacherCol) {
  const wantedCourses = {};

  for (let i = 0; i < courses.length; i++) {
    wantedCourses[stringKey_(courses[i])] = true;
  }

  const grid = sheet
    .getRange(CSE_START_ROW, CSE_START_COL, CSE_END_ROW - CSE_START_ROW + 1, CSE_END_COL - CSE_START_COL + 1)
    .getValues();

  const usage = {};
  const editedBlock = Math.floor((editedTeacherCol - CSE_START_COL) / 3);
  const editedGridRow = editedRow - CSE_START_ROW;

  for (let r = 0; r < grid.length; r++) {
    for (let block = 0; block < CSE_TOTAL_BLOCKS; block++) {
      // Skip edited block so old course value in the same row does not over-count.
      if (r === editedGridRow && block === editedBlock) continue;

      const secIndex = block * 3;
      const codeIndex = secIndex + 1;

      const sec = normalize_(grid[r][secIndex]);
      if (sec !== section) continue;

      const codeKey = stringKey_(grid[r][codeIndex]);
      if (codeKey && wantedCourses[codeKey]) {
        usage[codeKey] = (usage[codeKey] || 0) + 1;
      }
    }
  }

  return courses.filter(function(code) {
    const codeKey = stringKey_(code);
    const credit = Number(creditMap[codeKey]) || 1;
    const used = usage[codeKey] || 0;

    // Preserved old rule:
    // 3-credit and 0-credit courses can appear twice, others once.
    if (credit === 3 || credit === 0) return used < 2;
    return used < 1;
  });
}

/*************************************************
 * DROPDOWN SETUP / REFRESH
 ************************************************/

function setupDropdowns() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CSE_SHEET_NAME);
  const ui = SpreadsheetApp.getUi();

  if (!sheet) {
    ui.alert("Sheet Missing", `Sheet named ${CSE_SHEET_NAME} was not found.`, ui.ButtonSet.OK);
    return;
  }

  const offerings = getOfferingsData_();
  if (!offerings) {
    ui.alert("Sheet Missing", `Sheet named ${OFFERING_SHEET_NAME} was not found.`, ui.ButtonSet.OK);
    return;
  }

  const maps = buildOfferingMaps_(offerings);

  if (!maps.sections.length) {
    ui.alert("No Sections Found", "No section found in Course Offerings.", ui.ButtonSet.OK);
    return;
  }

  const sectionRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(maps.sections, true)
    .setAllowInvalid(false)
    .build();

  const range = sheet.getRange(
    CSE_START_ROW,
    CSE_START_COL,
    CSE_END_ROW - CSE_START_ROW + 1,
    CSE_END_COL - CSE_START_COL + 1
  );

  const validations = range.getDataValidations();

  for (let r = 0; r < validations.length; r++) {
    for (let c = 0; c < validations[0].length; c++) {
      if (c % 3 === 0) {
        validations[r][c] = sectionRule;
      }
    }
  }

  range.setDataValidations(validations);

  ui.alert(
    "Setup Complete",
    "Section dropdowns have been initialized in CSE sheet.",
    ui.ButtonSet.OK
  );
}

function refreshUnselectedDropdowns() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const ui = SpreadsheetApp.getUi();

  if (sheet.getName() !== CSE_SHEET_NAME) return;

  const offerings = getOfferingsData_();
  if (!offerings) return;

  const maps = buildOfferingMaps_(offerings);

  const sectionRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(maps.sections, true)
    .setAllowInvalid(false)
    .build();

  const range = sheet.getRange(
    CSE_START_ROW,
    CSE_START_COL,
    CSE_END_ROW - CSE_START_ROW + 1,
    CSE_END_COL - CSE_START_COL + 1
  );

  const values = range.getValues();
  const validations = range.getDataValidations();
  const teacherRuleCache = {};

  for (let r = 0; r < values.length; r++) {
    for (let c = 0; c < values[0].length; c++) {
      const blockPosition = c % 3;

      if (blockPosition === 0 && !values[r][c]) {
        validations[r][c] = sectionRule;
      }

      if (blockPosition === 2 && values[r][c - 2] && !values[r][c]) {
        const section = normalize_(values[r][c - 2]);
        const teachers = maps.sectionTeacherMap[section] || [];

        if (teachers.length) {
          if (!teacherRuleCache[section]) {
            teacherRuleCache[section] = SpreadsheetApp.newDataValidation()
              .requireValueInList(teachers, true)
              .setAllowInvalid(false)
              .build();
          }
          validations[r][c] = teacherRuleCache[section];
        }
      }
    }
  }

  range.setDataValidations(validations);
  ui.alert("Refresh Complete", "Unselected section and teacher dropdowns refreshed.", ui.ButtonSet.OK);
}

function refreshAllDropdownsPreserveValues() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const ui = SpreadsheetApp.getUi();

  if (sheet.getName() !== CSE_SHEET_NAME) return;

  const offerings = getOfferingsData_();
  if (!offerings) return;

  const maps = buildOfferingMaps_(offerings);

  const gridRange = sheet.getRange(
    CSE_START_ROW,
    CSE_START_COL,
    CSE_END_ROW - CSE_START_ROW + 1,
    CSE_END_COL - CSE_START_COL + 1
  );

  const values = gridRange.getValues();
  const validations = gridRange.getDataValidations();

  const sectionRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(maps.sections, true)
    .setAllowInvalid(false)
    .build();

  const teacherRuleCache = {};

  for (let r = 0; r < values.length; r++) {
    for (let block = 0; block < CSE_TOTAL_BLOCKS; block++) {
      const secIndex = block * 3;
      const codeIndex = secIndex + 1;
      const teacherIndex = secIndex + 2;

      const section = normalize_(values[r][secIndex]);
      const teacher = normalize_(values[r][teacherIndex]);

      validations[r][secIndex] = sectionRule;

      if (section) {
        const teachers = maps.sectionTeacherMap[section] || [];
        if (teachers.length) {
          if (!teacherRuleCache[section]) {
            teacherRuleCache[section] = SpreadsheetApp.newDataValidation()
              .requireValueInList(teachers, true)
              .setAllowInvalid(false)
              .build();
          }
          validations[r][teacherIndex] = teacherRuleCache[section];
        }
      }

      if (section && teacher) {
        const key = section + "|" + teacher;
        let courses = maps.teacherCourseMap[key] || [];
        courses = filterAvailableCourses_(
          sheet,
          section,
          courses,
          maps.creditMap,
          CSE_START_ROW + r,
          CSE_START_COL + teacherIndex
        );

        if (courses.length) {
          validations[r][codeIndex] = SpreadsheetApp.newDataValidation()
            .requireValueInList(courses, true)
            .setAllowInvalid(false)
            .build();
        }
      }
    }
  }

  gridRange.setDataValidations(validations);
  ui.alert("Refresh Complete", "All dropdowns refreshed and current values preserved.", ui.ButtonSet.OK);
}

/*************************************************
 * FACULTY / SECTION REFRESH
 ************************************************/

function refreshFaculty() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(FACULTY_SHEET_NAME);
  if (!sheet) return;

  if (!sheet.getRange("C5").getValue()) return;
  extractDataForTeacher(true);
}

function refreshSection() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SECTION_SHEET_NAME);
  if (!sheet) return;

  if (!sheet.getRange("C5").getValue()) return;
  extractDataForSection(true);
}

function refreshFacultySection() {
  refreshFaculty();
  refreshSection();
}

/*************************************************
 * FACULTY ROUTINE
 ************************************************/

function extractDataForTeacher(applyColor) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheet = ss.getSheetByName(DATA_SHEET_NAME);
  const targetSheet = ss.getSheetByName(FACULTY_SHEET_NAME);
  const ui = SpreadsheetApp.getUi();

  if (!sourceSheet || !targetSheet) return;

  const teacher = targetSheet.getRange("C5").getValue();
  if (!teacher) return;

  const teacherNorm = normalizeTeacherKey_(teacher);

  const dataDay = sourceSheet.getRange(DAY_DATA_RANGE).getValues();
  const dataEve = sourceSheet.getRange(EVENING_DATA_RANGE).getValues();

  const timeSlotDay = generateTimeSlots();

  const filteredDataDay = [];
  const filteredDataEve = [];

  clearRoutineOutput_(targetSheet);

  /*************************************************
   * DAY SHIFT
   ************************************************/

  let currentDay = "";

  for (let i = 0; i < dataDay.length; i++) {
    const row = dataDay[i];
    const foundDay = convertDayToFull(row[0]);
    if (foundDay) currentDay = foundDay;

    const fullDay = currentDay;
    if (!fullDay) continue;

    // Morning block: C, F, I, L, O, R
    for (let j = 2; j <= 19 && j + 2 < row.length; j += 3) {
      if (normalizeTeacherKey_(row[j + 2]) === teacherNorm) {
        const slotIndex = Math.floor((j - 2) / 3);
        if (slotIndex >= timeSlotDay.length) continue;

        filteredDataDay.push([
          0,
          fullDay,
          row[1],
          timeSlotDay[slotIndex],
          row[j],
          row[j + 1],
          row[j + 2]
        ]);
      }
    }

    // Afternoon block: room from U/index 20, data from V onwards
    for (let j = 21; j <= 32 && j + 2 < row.length; j += 3) {
      if (normalizeTeacherKey_(row[j + 2]) === teacherNorm) {
        const slotIndex = 5 + Math.floor((j - 18) / 3);
        if (slotIndex >= timeSlotDay.length) continue;

        filteredDataDay.push([
          0,
          fullDay,
          row[20],
          timeSlotDay[slotIndex],
          row[j],
          row[j + 1],
          row[j + 2]
        ]);
      }
    }
  }

  /*************************************************
   * EVENING SHIFT - TWO-BLOCK LOGIC FROM WORKING CODE
   ************************************************/

  let currentEveDay = "";

  for (let i = 0; i < dataEve.length; i++) {
    const row = dataEve[i];
    const foundDay = convertDayToFull(row[0]);
    if (foundDay) currentEveDay = foundDay;

    const fullDay = currentEveDay;
    if (!fullDay) continue;

    const timeSlotEve = generateEveningTimeSlots(fullDay);

    // Evening first block: room from B/index 1, data from C to R
    for (let j = 2; j <= 17 && j + 2 < row.length; j += 3) {
      if (teacherMatches(row[j + 2], teacher)) {
        const slotIndex = Math.floor((j - 2) / 3);
        if (slotIndex >= timeSlotEve.length) continue;

        filteredDataEve.push([
          0,
          fullDay,
          row[1],
          timeSlotEve[slotIndex],
          row[j],
          row[j + 1],
          row[j + 2]
        ]);
      }
    }

    // Evening second block: room from U/index 20, data from S to AI
    for (let j = 18; j <= 33 && j + 2 < row.length; j += 3) {
      if (teacherMatches(row[j + 2], teacher)) {
        const slotIndex = 5 + Math.floor((j - 18) / 3);
        if (slotIndex >= timeSlotEve.length) continue;

        filteredDataEve.push([
          0,
          fullDay,
          row[20],
          timeSlotEve[slotIndex],
          row[j],
          row[j + 1],
          row[j + 2]
        ]);
      }
    }
  }

  if (filteredDataDay.length === 0 && filteredDataEve.length === 0) {
    ui.alert("No Routine Found", `No routine found for Faculty: ${teacher}`, ui.ButtonSet.OK);
    return;
  }

  renderRoutine_(filteredDataDay, filteredDataEve, targetSheet, applyColor);
}

/*************************************************
 * SECTION ROUTINE
 ************************************************/

function extractDataForSection(applyColor) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheet = ss.getSheetByName(DATA_SHEET_NAME);
  const targetSheet = ss.getSheetByName(SECTION_SHEET_NAME);
  const ui = SpreadsheetApp.getUi();

  if (!sourceSheet || !targetSheet) return;

  const section = targetSheet.getRange("C5").getValue();
  if (!section) {
    ui.alert("Missing Section", "Please enter a valid section in C5.", ui.ButtonSet.OK);
    return;
  }

  const sectionNorm = normalize_(section);

  const dataDay = sourceSheet.getRange(DAY_DATA_RANGE).getValues();
  const dataEve = sourceSheet.getRange(EVENING_DATA_RANGE).getValues();

  const timeSlotDay = generateTimeSlots();

  const filteredDataDay = [];
  const filteredDataEve = [];

  clearRoutineOutput_(targetSheet);

  /*************************************************
   * DAY SHIFT
   ************************************************/

  let currentDay = "";

  for (let i = 0; i < dataDay.length; i++) {
    const row = dataDay[i];
    const foundDay = convertDayToFull(row[0]);
    if (foundDay) currentDay = foundDay;

    const day = currentDay;
    if (!day) continue;

    // Morning block: C, F, I, L, O, R
    for (let j = 2; j <= 19 && j + 2 < row.length; j += 3) {
      if (normalize_(row[j]) === sectionNorm) {
        const slotIndex = Math.floor((j - 2) / 3);
        if (slotIndex >= timeSlotDay.length) continue;

        filteredDataDay.push([
          0,
          day,
          row[1],
          timeSlotDay[slotIndex],
          row[j],
          row[j + 1],
          row[j + 2]
        ]);
      }
    }

    // Afternoon block: room from U/index 20, data from V onwards
    for (let j = 21; j <= 32 && j + 2 < row.length; j += 3) {
      if (normalize_(row[j]) === sectionNorm) {
        const slotIndex = 5 + Math.floor((j - 18) / 3);
        if (slotIndex >= timeSlotDay.length) continue;

        filteredDataDay.push([
          0,
          day,
          row[20],
          timeSlotDay[slotIndex],
          row[j],
          row[j + 1],
          row[j + 2]
        ]);
      }
    }
  }

  /*************************************************
   * EVENING SHIFT - TWO-BLOCK LOGIC FROM WORKING CODE
   *************************************************/

  let currentEveDay = "";

  for (let i = 0; i < dataEve.length; i++) {
    const row = dataEve[i];
    const foundDay = convertDayToFull(row[0]);
    if (foundDay) currentEveDay = foundDay;

    const day = currentEveDay;
    if (!day) continue;

    const timeSlotEve = generateEveningTimeSlots(day);

    // Evening first block: room from B/index 1, data from C to R
    for (let j = 2; j <= 17 && j + 2 < row.length; j += 3) {
      if (sectionCellContains_(row[j], sectionNorm)) {
        const slotIndex = Math.floor((j - 2) / 3);
        if (slotIndex >= timeSlotEve.length) continue;

        filteredDataEve.push([
          0,
          day,
          row[1],
          timeSlotEve[slotIndex],
          row[j],
          row[j + 1],
          row[j + 2]
        ]);
      }
    }

    // Evening second block: room from U/index 20, data from S to AI
    for (let j = 18; j <= 33 && j + 2 < row.length; j += 3) {
      if (sectionCellContains_(row[j], sectionNorm)) {
        const slotIndex = 5 + Math.floor((j - 18) / 3);
        if (slotIndex >= timeSlotEve.length) continue;

        filteredDataEve.push([
          0,
          day,
          row[20],
          timeSlotEve[slotIndex],
          row[j],
          row[j + 1],
          row[j + 2]
        ]);
      }
    }
  }

  if (filteredDataDay.length === 0 && filteredDataEve.length === 0) {
    ui.alert("No Routine Found", `No data found for Section: ${section}`, ui.ButtonSet.OK);
    return;
  }

  renderRoutine_(filteredDataDay, filteredDataEve, targetSheet, applyColor);
}

/*************************************************
 * ROUTINE RENDERING
 *************************************************/

function renderRoutine_(dayData, eveData, sheet, applyColor) {
  sortFilteredData(dayData);
  sortFilteredData(eveData);

  const rows = [];
  const backgrounds = [];
  let serial = 1;

  if (dayData.length) {
    const dayBlock = buildRowsWithGapsAndConflicts_(dayData, serial, applyColor);
    rows.push.apply(rows, dayBlock.rows);
    backgrounds.push.apply(backgrounds, dayBlock.backgrounds);
    serial = dayBlock.nextSerial;
  }

  if (eveData.length) {
    if (dayData.length) {
      rows.push(blankRow_());
      backgrounds.push(blankBg_());
    }

    rows.push(["", "", "", "EVENING", "", "", ""]);
    backgrounds.push(blankBg_());

    const eveBlock = buildRowsWithGapsAndConflicts_(eveData, serial, applyColor);
    rows.push.apply(rows, eveBlock.rows);
    backgrounds.push.apply(backgrounds, eveBlock.backgrounds);
  }

  if (!rows.length) return;

  const range = sheet.getRange(OUTPUT_START_ROW, 1, rows.length, OUTPUT_COLS);
  range.setValues(rows);
  range.setFontWeight("bold");

  if (applyColor) {
    range.setBackgrounds(backgrounds);
  }
}

function buildRowsWithGapsAndConflicts_(data, startSerial, applyColor) {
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

    const currentOutputIndex = rows.length;
    rows.push(data[i]);
    backgrounds.push(blankBg_());

    if (
      applyColor &&
      i > 0 &&
      data[i][1] === data[i - 1][1] &&
      data[i][3] === data[i - 1][3]
    ) {
      conflictIndexes[currentOutputIndex] = true;

      for (let p = currentOutputIndex - 1; p >= 0; p--) {
        if (rows[p][0] !== "") {
          conflictIndexes[p] = true;
          break;
        }
      }
    }
  }

  if (applyColor) {
    Object.keys(conflictIndexes).forEach(function(index) {
      backgrounds[Number(index)] = conflictBg_();
    });
  }

  return {
    rows: rows,
    backgrounds: backgrounds,
    nextSerial: serial
  };
}

function clearRoutineOutput_(sheet) {
  const lastRow = Math.max(sheet.getLastRow(), 200);

  sheet
    .getRange(OUTPUT_START_ROW, 1, lastRow - OUTPUT_START_ROW + 1, OUTPUT_COLS)
    .clearContent()
    .setBackground(null)
    .setFontWeight("normal");
}

function blankRow_() {
  return ["", "", "", "", "", "", ""];
}

function blankBg_() {
  return [null, null, null, null, null, null, null];
}

function conflictBg_() {
  return ["#f28b82", "#f28b82", "#f28b82", "#f28b82", "#f28b82", "#f28b82", "#f28b82"];
}

/*************************************************
 * TIME SLOTS
 * These are copied from your previous working Ramadan version.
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
 * PDF DOWNLOAD WITH HEADER + FOOTER
 *************************************************/

function downloadCurrentSheetAsPDF() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheet = ss.getActiveSheet();
  const now = new Date();
  const timezone = Session.getScriptTimeZone();

  const dateStr = Utilities.formatDate(now, timezone, "dd-MMM-yyyy");
  const timeStr = Utilities.formatDate(now, timezone, "hh.mm a");
  const fullDateTimeStr = Utilities.formatDate(now, timezone, "dd-MMM-yyyy hh:mm a");

  const c5Value = sourceSheet.getRange("C5").getValue().toString().trim() || "Routine";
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
      .setValue("This PDF is generated by Department of CSE, NUBTK")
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
      headers: { Authorization: "Bearer " + token },
      muteHttpExceptions: true
    });

    const base64Data = Utilities.base64Encode(response.getBlob().getBytes());
    const safeFileName = fileName.replace(/"/g, "'");

    const html = `
      <html>
        <body style="font-family:sans-serif;text-align:center;padding-top:30px;">
          <b>Generating Routine PDF...</b>
          <script>
            const fileName = "${safeFileName}";
            const base64Data = "${base64Data}";
            const bytes = atob(base64Data);
            const arr = new Uint8Array(bytes.length);
            for (let i = 0; i < bytes.length; i++) arr[i] = bytes.charCodeAt(i);
            const blob = new Blob([arr], {type:"application/pdf"});
            const url = URL.createObjectURL(blob);
            const a = document.createElement("a");
            a.href = url;
            a.download = fileName;
            document.body.appendChild(a);
            a.click();
            setTimeout(() => google.script.host.close(), 2000);
          </script>
        </body>
      </html>
    `;

    SpreadsheetApp.getUi().showModalDialog(
      HtmlService.createHtmlOutput(html).setWidth(300).setHeight(150),
      "NUBTK Routine System"
    );

  } catch (err) {
    SpreadsheetApp.getUi().alert("PDF Error: " + err.toString());

  } finally {
    if (tempSheet) {
      ss.deleteSheet(tempSheet);
    }
  }
}

function copyColumnWidths_(sourceSheet, targetSheet, startCol, numCols) {
  for (let c = 0; c < numCols; c++) {
    targetSheet.setColumnWidth(startCol + c, sourceSheet.getColumnWidth(startCol + c));
  }
}

function getLastNonEmptyRowInColumns_(sheet, startCol, numCols) {
  const lastSheetRow = Math.max(sheet.getLastRow(), 1);
  const values = sheet.getRange(1, startCol, lastSheetRow, numCols).getValues();

  for (let i = values.length - 1; i >= 0; i--) {
    if (values[i].some(function(v) {
      return v !== "" && v !== null;
    })) {
      return i + 1;
    }
  }

  return 1;
}

/*************************************************
 * HELPER FUNCTIONS
 *************************************************/

function countCourseCodeUsage(data) {
  const usage = {};

  for (let row = 0; row < data.length; row++) {
    for (let block = 0; block < CSE_TOTAL_BLOCKS; block++) {
      const secCol = block * 3;
      const section = normalize_(data[row][secCol]);
      const code = stringKey_(data[row][secCol + 1]);

      if (section && code) {
        const key = section + "-" + code;
        usage[key] = (usage[key] || 0) + 1;
      }
    }
  }

  return usage;
}

function teacherMatches(cellValue, teacher) {
  if (!cellValue || !teacher) return false;

  const teacherNorm = normalizeTeacherKey_(teacher);

  const tokens = cellValue.toString()
    .split("/")
    .map(function(t) {
      return normalizeTeacherKey_(t);
    });

  return tokens.indexOf(teacherNorm) !== -1;
}

function sectionCellContains_(cellValue, sectionNorm) {
  if (!cellValue || !sectionNorm) return false;
  return normalize_(cellValue).indexOf(sectionNorm) !== -1;
}

function sortFilteredData(filteredData) {
  const dayOrder = ["Saturday", "Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday"];

  filteredData.sort(function(a, b) {
    const dayComparison = dayOrder.indexOf(a[1]) - dayOrder.indexOf(b[1]);
    if (dayComparison !== 0) return dayComparison;

    return parseStartTime_(a[3]) - parseStartTime_(b[3]);
  });
}

function parseStartTime_(slot) {
  if (!slot) return 999999;

  const start = slot.split(" - ")[0];
  const match = start.match(/(\d{1,2}):(\d{2})\s*(AM|PM)/i);

  if (!match) return 999999;

  let h = Number(match[1]);
  const m = Number(match[2]);
  const ap = match[3].toUpperCase();

  if (ap === "PM" && h !== 12) h += 12;
  if (ap === "AM" && h === 12) h = 0;

  return h * 60 + m;
}

function convertDayToFull(abbrDay) {
  const daysMap = {
    Sat: "Saturday",
    Sun: "Sunday",
    Mon: "Monday",
    Tue: "Tuesday",
    Wed: "Wednesday",
    Thu: "Thursday",
    Fri: "Friday"
  };

  return daysMap[abbrDay] || abbrDay;
}

function normalize_(value) {
  return value ? value.toString().trim().toUpperCase() : "";
}

function normalizeTeacherKey_(value) {
  return value ? value.toString().trim().replace(/\s+/g, "").toLowerCase() : "";
}

function stringKey_(value) {
  return value === null || typeof value === "undefined" ? "" : value.toString().trim();
}
