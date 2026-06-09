/**
 * Director Team Meeting Notes — create monthly docs and add weekly blocks.
 * This is the Gemini version with added email and link features.
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Director notes')
    .addItem('Create monthly notes doc', 'createMonthlyNotesDoc')
    .addItem('Add this week to monthly doc', 'addWeekToMonthlyDoc')
    .addToUi();
}

/**
 * Creates a new monthly Google Doc from the template in the output folder.
 */
function createMonthlyNotesDoc() {
  let step = 'Initializing script';
  try {
    trackProgress_(step = 'Validating output folder configuration');
    assertOutputFolderConfigured();
    
    trackProgress_(step = 'Calculating next meeting date');
    const meetingTuesday = nextTuesday(new Date());
    const fileName = formatMonthFileName(meetingTuesday);
    
    trackProgress_(step = 'Checking output folder for existing file');
    const folder = DriveApp.getFolderById(CONFIG.OUTPUT_FOLDER_ID);

    if (findFileInFolderByName_(folder, fileName)) {
      SpreadsheetApp.getUi().alert(
        'A document named "' + fileName + '" already exists in the output folder.'
      );
      return;
    }

    trackProgress_(step = 'Copying template file');
    const copyFile = DriveApp.getFileById(CONFIG.TEMPLATE_DOC_ID).makeCopy(
      fileName,
      folder
    );
    
    trackProgress_(step = 'Opening new document to fill data');
    const doc = DocumentApp.openById(copyFile.getId());
    const body = doc.getBody();
    
    trackProgress_(step = 'Filling week block in new document');
    fillWeekBlock(body, meetingTuesday, 0, body.getNumChildren() - 1);
    
    trackProgress_(step = 'Saving and closing document');
    doc.saveAndClose();

    trackProgress_(step = 'Linking date in spreadsheet');
    linkDateInSpreadsheet_(meetingTuesday, copyFile.getUrl());

    trackProgress_(step = 'Creating email draft reminder');
    createEmailDraft_(meetingTuesday, copyFile.getUrl());

    trackProgress_(step = 'Finished successfully');
    notifyDocCreated_(copyFile.getUrl(), fileName);

  } catch (error) {
    handleError_(step, error);
  }
}

/**
 * Inserts a new week block before the previous week's block in the monthly doc.
 */
function addWeekToMonthlyDoc() {
  let step = 'Initializing script';
  try {
    trackProgress_(step = 'Validating output folder configuration');
    assertOutputFolderConfigured();
    
    trackProgress_(step = 'Calculating next meeting date');
    const meetingTuesday = nextTuesday(new Date());
    const fileName = formatMonthFileName(meetingTuesday);
    
    trackProgress_(step = 'Searching for existing monthly document');
    const folder = DriveApp.getFolderById(CONFIG.OUTPUT_FOLDER_ID);
    const existingFile = findFileInFolderByName_(folder, fileName);

    if (!existingFile) {
      SpreadsheetApp.getUi().alert(
        'No monthly document named "' +
          fileName +
          '" was found. Run "Create monthly notes doc" first.'
      );
      return;
    }

    trackProgress_(step = 'Opening existing document');
    const doc = DocumentApp.openById(existingFile.getId());
    const body = doc.getBody();
    
    trackProgress_(step = 'Calculating insertion index');
    const insertIndex = getInsertIndexBeforeLastWeek_(body);
    
    trackProgress_(step = 'Copying template block into document');
    const blockLength = copyTemplateBlockIntoBody(body, insertIndex);
    const endIndex = insertIndex + blockLength - 1;
    
    trackProgress_(step = 'Filling week block content');
    fillWeekBlock(body, meetingTuesday, insertIndex, endIndex);
    
    trackProgress_(step = 'Saving and closing document');
    doc.saveAndClose();

    trackProgress_(step = 'Linking date in spreadsheet');
    linkDateInSpreadsheet_(meetingTuesday, existingFile.getUrl());

    trackProgress_(step = 'Creating email draft reminder');
    createEmailDraft_(meetingTuesday, existingFile.getUrl());

    trackProgress_(step = 'Finished successfully');
    notifyDocCreated_(existingFile.getUrl(), fileName + ' (week added)');

  } catch (error) {
    handleError_(step, error);
  }
}

// --- Date helpers ---

function nextTuesday(referenceDate) {
  const d = normalizeToMidnight_(referenceDate);
  const day = d.getDay();
  if (day === 2) {
    return d;
  }
  const daysUntilTuesday = (2 - day + 7) % 7 || 7;
  const result = new Date(d);
  result.setDate(result.getDate() + daysUntilTuesday);
  return normalizeToMidnight_(result);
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
  const headerText = Utilities.formatDate(
    meetingTuesday,
    tz,
    CONFIG.DATE_FORMAT_HEADER
  );

  replaceHeading1Placeholder_(body, startChildIndex, endChildIndex, headerText);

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

function getInsertIndexBeforeLastWeek_(body) {
  const h1Indices = findHeading1Indices_(body);
  if (h1Indices.length === 0) {
    return 0;
  }
  if (CONFIG.WEEKS_NEWEST_AT_TOP) {
    return h1Indices[0];
  }
  return h1Indices[h1Indices.length - 1];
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

function replaceHeading1Placeholder_(body, startIndex, endIndex, headerText) {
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
      para.setText(headerText);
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
  if (f && t) {
    return f + ' — ' + t;
  }
  return f || t;
}

function copyElementIntoBody_(sourceChild, targetBody, index) {
  const type = sourceChild.getType();

  switch (type) {
    case DocumentApp.ElementType.PARAGRAPH: {
      const src = sourceChild.asParagraph();
      // FIX: Use a zero-width space if text is completely empty to prevent errors
      const text = src.getText() || '\u200B'; 
      const dest = targetBody.insertParagraph(index, text);
      dest.setHeading(src.getHeading());
      copyAttributes_(src, dest);
      break;
    }
    case DocumentApp.ElementType.LIST_ITEM: {
      const src = sourceChild.asListItem();
      // FIX: Fallback for empty list items
      const text = src.getText() || '\u200B';
      const glyph = src.getGlyphType();
      const dest = targetBody.insertListItem(index, text);
      dest.setGlyphType(glyph);
      dest.setNestingLevel(src.getNestingLevel());
      copyAttributes_(src, dest);
      break;
    }
    case DocumentApp.ElementType.TABLE: {
      copyTableIntoBody_(sourceChild.asTable(), targetBody, index);
      break;
    }
    case DocumentApp.ElementType.HORIZONTAL_RULE: {
      targetBody.insertHorizontalRule(index);
      break;
    }
    case DocumentApp.ElementType.PAGE_BREAK: {
      targetBody.insertPageBreak(index);
      break;
    }
    default:
      break;
  }
}

function copyTableIntoBody_(srcTable, targetBody, index) {
  const numRows = srcTable.getNumRows();
  if (numRows === 0) {
    return;
  }
  const numCols = srcTable.getRow(0).getNumCells();
  const emptyRows = [];
  for (let r = 0; r < numRows; r++) {
    emptyRows.push(Array(numCols).fill(''));
  }
  const table = targetBody.insertTable(index, emptyRows);

  for (let r = 0; r < numRows; r++) {
    for (let c = 0; c < numCols; c++) {
      const srcCell = srcTable.getCell(r, c);
      const destCell = table.getCell(r, c);
      destCell.clear();
      const n = srcCell.getNumChildren();
      for (let i = 0; i < n; i++) {
        appendCellChild_(srcCell.getChild(i), destCell);
      }
    }
  }
}

function appendCellChild_(sourceChild, destCell) {
  const type = sourceChild.getType();
  if (type === DocumentApp.ElementType.PARAGRAPH) {
    const src = sourceChild.asParagraph();
    // FIX: Fallback for empty paragraphs in tables
    const text = src.getText() || '\u200B';
    const dest = destCell.appendParagraph(text);
    dest.setHeading(src.getHeading());
    copyAttributes_(src, dest);
  } else if (type === DocumentApp.ElementType.LIST_ITEM) {
    const src = sourceChild.asListItem();
    // FIX: Fallback for empty list items in tables
    const text = src.getText() || '\u200B';
    const dest = destCell.appendListItem(text);
    dest.setGlyphType(src.getGlyphType());
    copyAttributes_(src, dest);
  }
}

function copyAttributes_(source, dest) {
  const attrs = source.getAttributes();
  if (attrs) {
    dest.setAttributes(attrs);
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

/**
 * Logs a step to the Logger and displays a toast message.
 */
function trackProgress_(stepMessage) {
  Logger.log('[PROGRESS] ' + stepMessage);
  try {
    SpreadsheetApp.getActiveSpreadsheet().toast(stepMessage, 'Running...', 5);
  } catch(e) {
    // Ignore silently if script isn't bound directly to a spreadsheet UI
  }
}

/**
 * Handles errors by displaying an alert with the context of the last executed step.
 */
function handleError_(step, error) {
  const errorMsg = 'Failed during step:\n> ' + step + '\n\nError Details:\n' + error.message;
  Logger.log('[ERROR] ' + errorMsg);
  try {
    SpreadsheetApp.getUi().alert('Script Failed', errorMsg, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch(e) {
    // Fallback if UI is not available
  }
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

// ==========================================
// NEW FEATURE HELPER FUNCTIONS
// ==========================================

/**
 * Feature 1: Finds the row matching targetDate and converts Column A into a hyperlink text object.
 */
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
      
      // Use RichText to set link without breaking potential cell date format calculations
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
 * Feature 2: Gathers upcoming meeting details and generates a styled draft in Gmail.
 */
function createEmailDraft_(meetingTuesday, docUrl) {
  let row;
  try {
    row = getScheduleRowForDate(meetingTuesday);
  } catch (e) {
    // Graceful fallback row if target data row isn't found
    row = { devotions: '[Name]', focus: '[Focus]', topicLeader: '[Name of topic leader]' };
  }

  const tz = Session.getScriptTimeZone();
  // Format matching: Tuesday, 19 May 2026
  const dateStr = Utilities.formatDate(meetingTuesday, tz, 'EEEE, d MMMM yyyy');
  const monthName = Utilities.formatDate(meetingTuesday, tz, 'MMMM');
  
  const subject = 'Director Team Meeting Reminder: ' + dateStr;
  const focusLine = buildFocusLine_(row.focus, row.topicLeader);

  const htmlBody = 
    '<p>Hello Directors! Here’s a reminder about our next Director Team meeting.</p>' +
    '<p>' + dateStr + '<br>' +
    '9:00-11:00pm in the Green Curtain Room<br>' +
    'Devotion: ' + (row.devotions || '[Name]') + '<br>' +
    'Focus: ' + (focusLine || '[Focus] — [Name of topic leader]') + '</p>' +
    '<p>Here are the <a href="' + docUrl + '" style="text-decoration: underline;">NOTES document for ' + monthName + '</a>.</p>';

  GmailApp.createDraft('nrg_directors@sill.org', subject, '', { htmlBody: htmlBody });
}