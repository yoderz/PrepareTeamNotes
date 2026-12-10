/**
 * Director Team Meeting Notes — create monthly docs and add weekly blocks.
 * Summary to email
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Director notes')
    .addItem('Create monthly notes doc', 'createMonthlyNotesDoc')
    .addItem('Create monthly notes doc for a date…', 'createMonthlyNotesDocForDate')
    .addItem('Add this week to monthly doc', 'addWeekToMonthlyDoc')
    .addToUi();
}

/**
 * Creates next month's notes doc, starting at that month's first Tuesday.
 * Works from the first week of the current month onward — it does not wait
 * until the last week, when the upcoming Tuesday happens to fall in the new month.
 */
function createMonthlyNotesDoc() {
  createMonthlyNotesForMeeting_(firstTuesdayOfNextMonth_(new Date()));
}

/**
 * Prompts for yyyy-mm-dd and creates that month's notes doc,
 * starting at the first Tuesday of the month.
 */
function createMonthlyNotesDocForDate() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt(
    'Create monthly notes doc',
    'Enter any date in the month to generate, as yyyy-mm-dd (example: 2026-04-01).\n\n' +
      'The document is named for that month and starts with its first Tuesday.',
    ui.ButtonSet.OK_CANCEL
  );
  if (response.getSelectedButton() !== ui.Button.OK) {
    return;
  }

  const parsed = parseIsoDate_(response.getResponseText());
  if (!parsed) {
    ui.alert(
      'That date is not valid. Enter it as yyyy-mm-dd, for example 2026-04-01.'
    );
    return;
  }

  const meetingTuesday = firstTuesdayOfMonth_(parsed.getFullYear(), parsed.getMonth());
  createMonthlyNotesForMeeting_(meetingTuesday);
}

/**
 * Creates a new monthly Google Doc from the template in the output folder.
 * @param {Date} meetingTuesday First meeting Tuesday to write into the new doc.
 */
function createMonthlyNotesForMeeting_(meetingTuesday) {
  let step = 'Initializing script';
  let docUrl = null;
  let fileName = '';
  let accumulatedWarnings = [];
  let docFile = null;

  // --- CRITICAL PATH (Failure here completely aborts execution) ---
  try {
    trackProgress_(step = 'Validating output folder configuration');
    assertOutputFolderConfigured();
    
    trackProgress_(step = 'Calculating first Tuesday of the target month');
    meetingTuesday = normalizeToMidnight_(meetingTuesday);
    fileName = formatMonthFileName(meetingTuesday);
    
    trackProgress_(step = 'Checking output folder for existing file');
    const folder = DriveApp.getFolderById(CONFIG.OUTPUT_FOLDER_ID);

    if (findFileInFolderByName_(folder, fileName)) {
      SpreadsheetApp.getUi().alert(
        'A document named "' + fileName + '" already exists in the output folder.'
      );
      return;
    }

    trackProgress_(step = 'Copying template file');
    docFile = DriveApp.getFileById(CONFIG.TEMPLATE_DOC_ID).makeCopy(
      fileName,
      folder
    );
    docUrl = docFile.getUrl();

  } catch (error) {
    handleError_(step, error);
    return;
  }

  // --- NON-CRITICAL PATH (Errors logged, sequence moves forward sequentially) ---
  if (docFile && meetingTuesday) {
    
    // Step: Filling Document Content Block
    try {
      trackProgress_(step = 'Opening new document to fill data');
      const doc = DocumentApp.openById(docFile.getId());
      const body = doc.getBody();
      
      trackProgress_(step = 'Filling week block in new document');
      fillWeekBlock(body, meetingTuesday, 0, body.getNumChildren() - 1);
      
      trackProgress_(step = 'Saving and closing document');
      doc.saveAndClose();
    } catch (error) {
      const lineNum = getLineNumber_(error);
      const warnMsg = `Filling Week Block Content (Line ${lineNum}): ${error.message}`;
      Logger.log('[WARN] ' + warnMsg);
      accumulatedWarnings.push(warnMsg);
    }
    
    // Step: Spreadsheet Hyperlinking
    try {
      trackProgress_('Linking date in spreadsheet');
      linkDateInSpreadsheet_(meetingTuesday, docUrl);
    } catch (error) {
      const lineNum = getLineNumber_(error);
      const warnMsg = `Spreadsheet Linking (Line ${lineNum}): ${error.message}`;
      Logger.log('[WARN] ' + warnMsg);
      accumulatedWarnings.push(warnMsg);
    }

    // Step: Email Draft Generation
    try {
      trackProgress_('Creating email draft reminder');
      createEmailDraft_(meetingTuesday, docUrl);
    } catch (error) {
      const lineNum = getLineNumber_(error);
      const warnMsg = `Email Draft Creation (Line ${lineNum}): ${error.message}`;
      Logger.log('[WARN] ' + warnMsg);
      accumulatedWarnings.push(warnMsg);
    }
  }

  // --- FINALIZATION DISPATCH ---
  if (accumulatedWarnings.length > 0) {
    reportWarnings_(fileName + ' created with warnings', accumulatedWarnings, docUrl);
  } else {
    trackProgress_('Finished successfully');
    notifyDocCreated_(docUrl, fileName);
  }
}

/**
 * Inserts a new week block before the previous week's block in the monthly doc.
 */
function addWeekToMonthlyDoc() {
  let step = 'Initializing script';
  let docUrl = null;
  let fileName = '';
  let meetingTuesday = null;
  let accumulatedWarnings = [];
  let existingFile = null;

  // --- CRITICAL PATH ---
  try {
    trackProgress_(step = 'Validating output folder configuration');
    assertOutputFolderConfigured();
    
    trackProgress_(step = 'Calculating next meeting date');
    meetingTuesday = nextTuesday(new Date());
    fileName = formatMonthFileName(meetingTuesday);
    
    trackProgress_(step = 'Searching for existing monthly document');
    const folder = DriveApp.getFolderById(CONFIG.OUTPUT_FOLDER_ID);
    existingFile = findFileInFolderByName_(folder, fileName);

    if (!existingFile) {
      SpreadsheetApp.getUi().alert(
        'No monthly document named "' +
          fileName +
          '" was found. Run "Create monthly notes doc" first.'
      );
      return;
    }
    docUrl = existingFile.getUrl();

  } catch (error) {
    handleError_(step, error);
    return;
  }

  // --- NON-CRITICAL PATH ---
  if (existingFile && meetingTuesday) {
    
    // Step: Modifying Document Content Block
    try {
      trackProgress_(step = 'Opening existing document');
      const doc = DocumentApp.openById(existingFile.getId());
      const body = doc.getBody();
      
      trackProgress_(step = 'Calculating insertion index');
      const insertIndex = getInsertIndexAbovePreviousWeek_(body, meetingTuesday);
      
      trackProgress_(step = 'Cloning template block layout into document');
      const blockLength = copyTemplateBlockIntoBody(body, insertIndex);
      const endIndex = insertIndex + blockLength - 1;
      
      trackProgress_(step = 'Filling week block content');
      fillWeekBlock(body, meetingTuesday, insertIndex, endIndex);
      
      trackProgress_(step = 'Saving and closing document');
      doc.saveAndClose();
    } catch (error) {
      const lineNum = getLineNumber_(error);
      const warnMsg = `Adding Week Block Content (Line ${lineNum}): ${error.message}`;
      Logger.log('[WARN] ' + warnMsg);
      accumulatedWarnings.push(warnMsg);
    }
    
    // Step: Spreadsheet Hyperlinking
    try {
      trackProgress_('Linking date in spreadsheet');
      linkDateInSpreadsheet_(meetingTuesday, docUrl);
    } catch (error) {
      const lineNum = getLineNumber_(error);
      const warnMsg = `Spreadsheet Linking (Line ${lineNum}): ${error.message}`;
      Logger.log('[WARN] ' + warnMsg);
      accumulatedWarnings.push(warnMsg);
    }

    // Step: Email Draft Generation
    try {
      trackProgress_('Creating email draft reminder');
      createEmailDraft_(meetingTuesday, docUrl);
    } catch (error) {
      const lineNum = getLineNumber_(error);
      const warnMsg = `Email Draft Creation (Line ${lineNum}): ${error.message}`;
      Logger.log('[WARN] ' + warnMsg);
      accumulatedWarnings.push(warnMsg);
    }
  }

  // --- FINALIZATION DISPATCH ---
  if (accumulatedWarnings.length > 0) {
    reportWarnings_(fileName + ' modified with warnings', accumulatedWarnings, docUrl);
  } else {
    trackProgress_('Finished successfully');
    notifyDocCreated_(docUrl, fileName + ' (week added)');
  }
}

// --- Date helpers ---

/**
 * Calculates the upcoming Tuesday. If executed on a Tuesday, 
 * it systematically rolls forward 7 days to the following week.
 */
function nextTuesday(referenceDate) {
  const d = normalizeToMidnight_(referenceDate);
  const day = d.getDay();
  
  const daysUntilTuesday = (2 - day + 7) % 7 || 7;
  const result = new Date(d);
  result.setDate(result.getDate() + daysUntilTuesday);
  return normalizeToMidnight_(result);
}

/**
 * First Tuesday of the calendar month after referenceDate.
 * Month index is allowed to be 12; Date rolls that into January of the next year.
 */
function firstTuesdayOfNextMonth_(referenceDate) {
  const d = normalizeToMidnight_(referenceDate);
  return firstTuesdayOfMonth_(d.getFullYear(), d.getMonth() + 1);
}

/**
 * @param {number} year Full year
 * @param {number} monthIndex 0-based month (Date-compatible; 12 means January next year)
 */
function firstTuesdayOfMonth_(year, monthIndex) {
  const d = new Date(year, monthIndex, 1);
  d.setHours(0, 0, 0, 0);
  const daysUntilTuesday = (2 - d.getDay() + 7) % 7;
  d.setDate(d.getDate() + daysUntilTuesday);
  return normalizeToMidnight_(d);
}

/**
 * Parses a calendar date in yyyy-mm-dd. Returns null when the text
 * does not match that form or is not a real calendar day.
 * @param {string} text
 * @return {Date|null}
 */
function parseIsoDate_(text) {
  const match = String(text || '').trim().match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) {
    return null;
  }
  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  if (month < 1 || month > 12) {
    return null;
  }
  const parsed = new Date(year, month - 1, day);
  parsed.setHours(0, 0, 0, 0);
  if (
    parsed.getFullYear() !== year ||
    parsed.getMonth() !== month - 1 ||
    parsed.getDate() !== day
  ) {
    return null;
  }
  return parsed;
}

function formatMonthFileName(date) {
  const tz = Session.getScriptTimeZone();
  const yyyy = Utilities.formatDate(date, tz, 'yyyy');
  const mm = Utilities.formatDate(date, tz, 'MM');
  const mmm = Utilities.formatDate(date, tz, 'MMM');
  return yyyy + '-' + mm + ' NOTES ' + mmm + ' Director Team Meetings';
}

function getScheduleRowForDate(targetDate) {
  const ss = SpreadsheetApp.openById(CONFIG.SCHEDULE_SPREADSHEET_ID);
  const sheet = CONFIG.SCHEDULE_SHEET_NAME
    ? ss.getSheetByName(CONFIG.SCHEDULE_SHEET_NAME)
    : ss.getSheets()[0];
  if (!sheet) {
    throw new Error('Schedule sheet not found.');
  }

  const targetKey = formatDateKey_(targetDate);
  const data = sheet.getDataRange().getValues();

  for (let r = 0; r < data.length; r++) {
    const row = data[r];
    const parsed = parseSheetDate_(row[CONFIG.COL_DATE]);
    if (!parsed) {
      continue;
    }
    if (formatDateKey_(parsed) === targetKey) {
      return {
        date: parsed,
        devotions: stringValue_(row[CONFIG.COL_DEVOTIONS]),
        focus: stringValue_(row[CONFIG.COL_FOCUS]),
        topicLeader: stringValue_(row[CONFIG.COL_TOPIC_LEADER]),
        weeklyTopic: stringValue_(row[CONFIG.COL_WEEKLY_TOPIC]),
      };
    }
  }

  throw new Error(
    'No schedule row found for ' +
      Utilities.formatDate(targetDate, Session.getScriptTimeZone(), CONFIG.DATE_FORMAT_INLINE)
  );
}

// --- Document fill ---

function fillWeekBlock(body, meetingTuesday, startChildIndex, endChildIndex) {
  const tz = Session.getScriptTimeZone();
  const headerRow = getScheduleRowForDate(meetingTuesday);
  const dateText = Utilities.formatDate(
    meetingTuesday,
    tz,
    CONFIG.DATE_FORMAT_HEADER
  );
  const headerText = buildHeading1Text_(dateText, headerRow.weeklyTopic);

  replaceHeading1Placeholder_(
    body,
    startChildIndex,
    endChildIndex,
    headerText,
    headerRow.weeklyTopic
  );

  const nextWeekDate = addDays_(meetingTuesday, 7);
  const twoWeeksDate = addDays_(meetingTuesday, 14);
  const nextWeekRow = getScheduleRowForDate(nextWeekDate);
  const twoWeeksRow = getScheduleRowForDate(twoWeeksDate);

  fillComingUpSection_(
    body,
    startChildIndex,
    endChildIndex,
    CONFIG.H2_NEXT_WEEK,
    nextWeekDate,
    nextWeekRow
  );
  fillComingUpSection_(
    body,
    startChildIndex,
    endChildIndex,
    CONFIG.H2_TWO_WEEKS,
    twoWeeksDate,
    twoWeeksRow
  );
}

function copyTemplateBlockIntoBody(targetBody, insertIndex) {
  const templateBody = DocumentApp.openById(CONFIG.TEMPLATE_DOC_ID).getBody();
  const numChildren = templateBody.getNumChildren();
  for (let i = 0; i < numChildren; i++) {
    copyElementIntoBody_(templateBody.getChild(i), targetBody, insertIndex + i);
  }
  return numChildren;
}

// --- Private helpers ---

function assertOutputFolderConfigured() {
  if (
    !CONFIG.OUTPUT_FOLDER_ID ||
    CONFIG.OUTPUT_FOLDER_ID === 'PASTE_DRIVE_FOLDER_ID'
  ) {
    throw new Error(
      'Set CONFIG.OUTPUT_FOLDER_ID in Config.gs to your Drive folder ID.'
    );
  }
}

function getLineNumber_(error) {
  if (!error || !error.stack) return 'Unknown Line';
  const stackLines = error.stack.split('\n');
  for (let i = 0; i < stackLines.length; i++) {
    const line = stackLines[i];
    if (line.includes('Code:')) {
      const match = line.match(/Code:(\d+)/);
      if (match) return match[1];
    }
    const standardMatch = line.match(/:(\d+):/);
    if (standardMatch) return standardMatch[1];
  }
  return 'Unknown Line';
}

/**
 * Index where a new week block should be inserted so it sits directly above
 * the week that precedes it chronologically. Position in the file is not
 * treated as date order: headings are matched by the date they start with.
 * @param {GoogleAppsScript.Document.Body} body
 * @param {Date} meetingTuesday
 * @return {number}
 */
function getInsertIndexAbovePreviousWeek_(body, meetingTuesday) {
  const h1Indices = findHeading1Indices_(body);
  if (h1Indices.length === 0) {
    return 0;
  }

  const newTime = normalizeToMidnight_(meetingTuesday).getTime();
  let precedingIndex = -1;
  let precedingTime = -1;

  for (let i = 0; i < h1Indices.length; i++) {
    const headingDate = parseHeading1Date_(body.getChild(h1Indices[i]).asParagraph().getText());
    if (!headingDate) {
      continue;
    }
    const headingTime = headingDate.getTime();
    if (headingTime < newTime && headingTime > precedingTime) {
      precedingTime = headingTime;
      precedingIndex = h1Indices[i];
    }
  }

  if (precedingIndex >= 0) {
    return precedingIndex;
  }

  // This meeting is older than every dated week already in the file,
  // so it belongs after those blocks (newest stays above it).
  return body.getNumChildren();
}

function findHeading1Indices_(body) {
  const indices = [];
  const n = body.getNumChildren();
  for (let i = 0; i < n; i++) {
    const child = body.getChild(i);
    if (
      child.getType() === DocumentApp.ElementType.PARAGRAPH &&
      child.asParagraph().getHeading() === DocumentApp.ParagraphHeading.HEADING1
    ) {
      indices.push(i);
    }
  }
  return indices;
}

/**
 * Last child index of the week that starts at weekStart (the child before
 * the next Heading 1, or the end of the body).
 */
function endIndexOfWeekBlock_(body, weekStart) {
  const n = body.getNumChildren();
  for (let i = weekStart + 1; i < n; i++) {
    const child = body.getChild(i);
    if (
      child.getType() === DocumentApp.ElementType.PARAGRAPH &&
      child.asParagraph().getHeading() === DocumentApp.ParagraphHeading.HEADING1
    ) {
      return i - 1;
    }
  }
  return n - 1;
}

/**
 * Heading 1 index whose date is targetDate, or -1. The heading text is the
 * formatted date, optionally followed by a tab and the weekly topic.
 */
function findHeading1IndexForDate_(body, targetDate) {
  const targetKey = formatDateKey_(targetDate);
  const h1Indices = findHeading1Indices_(body);
  for (let i = 0; i < h1Indices.length; i++) {
    const headingDate = parseHeading1Date_(
      body.getChild(h1Indices[i]).asParagraph().getText()
    );
    if (headingDate && formatDateKey_(headingDate) === targetKey) {
      return h1Indices[i];
    }
  }
  return -1;
}

/**
 * Calendar date at the start of a week Heading 1. Ignores a trailing tab
 * and weekly topic. Returns null for the template placeholder or unparsed text.
 * @param {string} headingText
 * @return {Date|null}
 */
function parseHeading1Date_(headingText) {
  const normalized = String(headingText || '')
    .replace(/\u00A0/g, ' ')
    .replace(/\u200B/g, '')
    .trim();
  if (!normalized || normalized.toUpperCase() === CONFIG.HEADER_PLACEHOLDER.toUpperCase()) {
    return null;
  }

  const datePortion = normalized.split('\t')[0].trim();
  const tz = Session.getScriptTimeZone();
  const candidates = [datePortion];
  const firstComma = datePortion.indexOf(',');
  if (firstComma !== -1) {
    candidates.push(datePortion.substring(firstComma + 1).trim());
  }

  const formats = [CONFIG.DATE_FORMAT_HEADER, 'MMMM d, yyyy', 'MMM d, yyyy'];
  for (let c = 0; c < candidates.length; c++) {
    for (let f = 0; f < formats.length; f++) {
      try {
        const parsed = Utilities.parseDate(candidates[c], tz, formats[f]);
        if (parsed && !isNaN(parsed.getTime())) {
          return normalizeToMidnight_(parsed);
        }
      } catch (e) {
        // Try the next format. Heading text that is not a date returns null.
      }
    }
  }
  return null;
}

function buildHeading1Text_(dateText, weeklyTopic) {
  const topic = (weeklyTopic || '').trim();
  if (!topic) {
    return dateText;
  }
  return dateText + '\t' + topic;
}

function applyHeading1RightTabStop_(para, body) {
  const offset = body.getPageWidth() - body.getMarginLeft() - body.getMarginRight();
  para.setAttributes({
    [DocumentApp.Attribute.TAB_STOPS]: [
      { offset: offset, alignment: DocumentApp.TabStopAlignment.END },
    ],
function replaceHeading1Placeholder_(body, startIndex, endIndex, headerText, weeklyTopic) {
  for (let i = startIndex; i <= endIndex; i++) {
    const child = body.getChild(i);
    if (child.getType() !== DocumentApp.ElementType.PARAGRAPH) {
      continue;
    }
    const para = child.asParagraph();
    if (para.getHeading() !== DocumentApp.ParagraphHeading.HEADING1) {
      continue;
    }
    const text = para.getText().trim();
    if (
      text === CONFIG.HEADER_PLACEHOLDER ||
      text.toUpperCase() === CONFIG.HEADER_PLACEHOLDER.toUpperCase()
    ) {
      const updatedText = headerText || '\u200B';
      para.setText(updatedText);
  
      return;
    }
  }
  throw new Error(
    'Heading 1 placeholder "' + CONFIG.HEADER_PLACEHOLDER + '" not found in week block.'
  );
}

function fillComingUpSection_(
  body,
  blockStart,
  blockEnd,
  h2TitleSubstring,
  sectionDate,
  row
) {
  const sectionRange = findH2SectionRange_(
    body,
    blockStart,
    blockEnd,
    h2TitleSubstring
  );
  if (!sectionRange) {
    throw new Error('Heading 2 section not found: "' + h2TitleSubstring + '"');
  }

  const tz = Session.getScriptTimeZone();
  const dateStr = Utilities.formatDate(
    sectionDate,
    tz,
    CONFIG.DATE_FORMAT_INLINE
  );
  const focusLine = buildFocusLine_(row.focus, row.topicLeader);

  for (let i = sectionRange.start + 1; i <= sectionRange.end; i++) {
    const child = body.getChild(i);
    if (child.getType() !== DocumentApp.ElementType.PARAGRAPH) {
      continue;
    }
    const para = child.asParagraph();
    if (para.getHeading() !== DocumentApp.ParagraphHeading.NORMAL) {
      continue;
    }
    let text = para.getText();
    text = fillLabelLine_(text, 'Date', dateStr);
    text = fillLabelLine_(text, 'devotions', row.devotions);
    text = fillLabelLine_(text, 'Focus', focusLine);
    
    if (!text || text.trim() === "") {
      text = "\u200B";
    }
    para.setText(text);
  }
}

function findH2SectionRange_(body, blockStart, blockEnd, titleSubstring) {
  const needle = titleSubstring.toLowerCase();
  let sectionStart = -1;

  for (let i = blockStart; i <= blockEnd; i++) {
    const child = body.getChild(i);
    if (child.getType() !== DocumentApp.ElementType.PARAGRAPH) {
      continue;
    }
    const para = child.asParagraph();
    const heading = para.getHeading();
    const textLower = para.getText().toLowerCase();

    if (heading === DocumentApp.ParagraphHeading.HEADING2) {
      if (sectionStart >= 0) {
        return { start: sectionStart, end: i - 1 };
      }
      if (textLower.indexOf(needle) !== -1) {
        sectionStart = i;
      }
    }
  }

  if (sectionStart >= 0) {
    return { start: sectionStart, end: blockEnd };
  }
  return null;
}

function fillLabelLine_(line, label, value) {
  if (!line || line.toLowerCase().indexOf(label.toLowerCase()) === -1) {
    return line;
  }
  const escaped = label.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const re = new RegExp('^(\\s*' + escaped + '\\s*:?\\s*)(.*)$', 'i');
  const match = line.match(re);
  if (!match) {
    return line;
  }
  const prefix = match[1];
  const trimmedValue = (value || '').trim();
  return prefix + trimmedValue;
}

function buildFocusLine_(focus, topicLeader) {
  const f = (focus || '').trim();
  const t = (topicLeader || '').trim();
 * Formats as "Focus, Details—TopicLeader", gracefully handling any empty fields.
 */
function buildFocusLine_(focus, details, topicLeader) {
  const cleanFocus = (focus || '').trim();
  const cleanDetails = (details || '').trim();
  const cleanTopicLeader = (topicLeader || '').trim();

  const topicPart = [cleanFocus, cleanDetails].filter(Boolean).join(', ');
  }
  return f || t;
}

function copyElementIntoBody_(sourceChild, targetBody, index) {
  const type = sourceChild.getType();
  try {
    switch (type) {
      case DocumentApp.ElementType.PARAGRAPH:
        targetBody.insertParagraph(index, sourceChild.copy().asParagraph());
        break;
      case DocumentApp.ElementType.LIST_ITEM:
        targetBody.insertListItem(index, sourceChild.copy().asListItem());
        break;
      case DocumentApp.ElementType.TABLE:
        targetBody.insertTable(index, sourceChild.copy().asTable());
        break;
      case DocumentApp.ElementType.HORIZONTAL_RULE:
        targetBody.insertHorizontalRule(index);
        break;
      case DocumentApp.ElementType.PAGE_BREAK:
        targetBody.insertPageBreak(index);
        break;
      default:
        break;
    }
  } catch (e) {
    Logger.log(`[WARN] Direct formatting copy failed on structural element type ${type}: ${e.message}`);
  }
}

function findFileInFolderByName_(folder, name) {
  const files = folder.getFilesByName(name);
  if (files.hasNext()) {
    return files.next();
  }
  return null;
}

// --- Tracking & Notification Helpers ---

function trackProgress_(stepMessage) {
  Logger.log('[PROGRESS] ' + stepMessage);
  try {
    SpreadsheetApp.getActiveSpreadsheet().toast(stepMessage, 'Running...', 5);
  } catch(e) {}
}

function handleError_(step, error) {
  const lineNum = getLineNumber_(error);
  const errorMsg = 'Critical Crash at Line ' + lineNum + ' during:\n> ' + step + '\n\nDetails:\n' + error.message;
  Logger.log('[FATAL ERROR] ' + errorMsg);
  try {
    SpreadsheetApp.getUi().alert('Script Terminated', errorMsg, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch(e) {}
}

function reportWarnings_(title, warnings, docUrl) {
  const summary = 'Document file action succeeded:\n' + docUrl + 
                  '\n\nHowever, secondary automation details failed to run fully:\n- ' + warnings.join('\n- ') +
                  '\n\nPlease double check these missing items manually.';
  try {
    SpreadsheetApp.getUi().alert('Completed with Warnings', summary, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch(e) {}
}

function notifyDocCreated_(url, name) {
  SpreadsheetApp.getActiveSpreadsheet().toast(
    'Open: ' + url,
    'Created: ' + name,
    30
  );
}

// --- Formatting Helpers ---

function normalizeToMidnight_(date) {
  const d = new Date(date);
  d.setHours(0, 0, 0, 0);
  return d;
}

function addDays_(date, days) {
  const d = normalizeToMidnight_(date);
  d.setDate(d.getDate() + days);
  return d;
}

function formatDateKey_(date) {
  return Utilities.formatDate(
    normalizeToMidnight_(date),
    Session.getScriptTimeZone(),
    CONFIG.DATE_COMPARE_KEY
  );
}

function parseSheetDate_(cell) {
  if (cell instanceof Date && !isNaN(cell.getTime())) {
    return normalizeToMidnight_(cell);
  }
  if (cell === '' || cell === null || cell === undefined) {
    return null;
  }
  const parsed = new Date(cell);
  if (!isNaN(parsed.getTime())) {
    return normalizeToMidnight_(parsed);
  }
  return null;
}

function stringValue_(cell) {
  if (cell === null || cell === undefined) {
    return '';
  }
  return String(cell).trim();
}

// --- Feature Helpers ---

function linkDateInSpreadsheet_(targetDate, docUrl) {
  const ss = SpreadsheetApp.openById(CONFIG.SCHEDULE_SPREADSHEET_ID);
  const sheet = CONFIG.SCHEDULE_SHEET_NAME 
    ? ss.getSheetByName(CONFIG.SCHEDULE_SHEET_NAME) 
    : ss.getSheets()[0];
  if (!sheet) return;

  const targetKey = formatDateKey_(targetDate);
  const data = sheet.getDataRange().getValues();

  for (let r = 0; r < data.length; r++) {
    const parsed = parseSheetDate_(data[r][CONFIG.COL_DATE]);
    if (parsed && formatDateKey_(parsed) === targetKey) {
      const cell = sheet.getRange(r + 1, CONFIG.COL_DATE + 1);
      const displayText = cell.getDisplayValue();
      
      const richText = SpreadsheetApp.newRichTextValue()
        .setText(displayText)
        .setLinkUrl(docUrl)
        .build();
      cell.setRichTextValue(richText);
      break;
    }
  }
}

/**
 * Looks for the "Summary of Strategic Discussions" H2 inside the previous week's block.
 * Finds that week by its Heading 1 date (not by position in the file), then the summary
 * section under that date. Strips formatting/bullets and bundles the text contents.
 */
function getPreviousWeekSummary_(meetingTuesday) {
  const prevTuesday = addDays_(meetingTuesday, -7);
  const fileName = formatMonthFileName(prevTuesday);
  const folder = DriveApp.getFolderById(CONFIG.OUTPUT_FOLDER_ID);
  const file = findFileInFolderByName_(folder, fileName);
  
  if (!file) return '';

  const doc = DocumentApp.openById(file.getId());
  const body = doc.getBody();

  const weekStart = findHeading1IndexForDate_(body, prevTuesday);
  if (weekStart === -1) return '';

  const weekEnd = endIndexOfWeekBlock_(body, weekStart);
  const sectionRange = findH2SectionRange_(
    body,
    weekStart,
    weekEnd,
    CONFIG.H2_SUMMARY
  );
  if (!sectionRange) return '';

  // Extract text content minus physical and programmatic bullet lists
  let summaryTextHtml = '';
  for (let i = sectionRange.start + 1; i <= sectionRange.end; i++) {
    const child = body.getChild(i);
    let text = '';
    
    if (child.getType() === DocumentApp.ElementType.PARAGRAPH) {
      text = child.asParagraph().getText().trim();
    } else if (child.getType() === DocumentApp.ElementType.LIST_ITEM) {
      text = child.asListItem().getText().trim(); // Lists naturally extract text-only
    }
    
    // RegEx to drop manually typed hyphens, asterisks, or raw bullet circles at the beginning of strings
    text = text.replace(/^[\u2022\u2023\u25E6\u2043\u2219*-]\s*/g, '');
    
    if (text) {
      summaryTextHtml += '<p>' + text + '</p>';
    }
  }
  
  return summaryTextHtml;
}

function createEmailDraft_(meetingTuesday, docUrl) {
  let row;
  try {
    row = getScheduleRowForDate(meetingTuesday);
  } catch (e) {
      devotions: '[Name]',
      focus: '[Focus]',
      details: '',
      topicLeader: '[Name of topic leader]',
    };
  }

  const tz = Session.getScriptTimeZone();
  const dateStr = Utilities.formatDate(meetingTuesday, tz, 'EEEE, d MMMM yyyy');
  const monthName = Utilities.formatDate(meetingTuesday, tz, 'MMMM');
  
  const subject = 'Director Team Meeting Reminder: ' + dateStr;
  const focusLine = buildFocusLine_(row.focus, row.details, row.topicLeader);

  // Fetch Summary data if it exists
  const pastSummary = getPreviousWeekSummary_(meetingTuesday);
  let summaryHtmlBlock = '';
  if (pastSummary) {
     trackProgress_(step = 'Adding summary');
    trackProgress_('Adding summary');
    summaryHtmlBlock = '<br><b>Summary of Strategic Discussions: </b>' + pastSummary;
  } else {
  }

  const htmlBody = 
    '<p>Hello Directors! Here’s a reminder about our next Director Team meeting.</p>' +
    '<p>' + dateStr + '<br>' +
    '9:00-11:00pm in the Green Curtain Room<br>' +
    'Devotion: ' + (row.devotions || '[Name]') + '<br>' +
    'Focus: ' + (focusLine || '[Focus]—[Name of topic leader]') + '</p>' +
    '<p>Here are the <a href="' + docUrl + '" style="text-decoration: underline;">NOTES document for ' + monthName + '</a>.</p>' +
    summaryHtmlBlock;

  GmailApp.createDraft(CONFIG.REMINDER_EMAIL, subject, '', { htmlBody: htmlBody });
}
