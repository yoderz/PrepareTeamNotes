/**
 * Director Team Meeting Notes — create monthly docs and add weekly blocks.
 * This is the version of the code that partially works (through Gemini)
 */



/** Last progress label shown when an error is caught (for alerts / Logger). */
var _lastProgressStep_ = '';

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

    trackProgress_(step = 'Finished successfully');
    notifyDocCreated_(existingFile.getUrl(), fileName + ' (week added)');

  } catch (error) {
    handleError_(step, error);
  }
}

// --- Date helpers ---

/**
 * Returns the upcoming team-meeting Tuesday.
 * If referenceDate is already Tuesday, that date is used; otherwise the next Tuesday.
 *
 * @param {Date} referenceDate
 * @return {Date}
 */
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

/**
 * @param {Date} date
 * @return {string} e.g. "2026-06 NOTES Jun Director Team Meetings"
 */
function formatMonthFileName(date) {
  const tz = Session.getScriptTimeZone();
  const yyyy = Utilities.formatDate(date, tz, 'yyyy');
  const mm = Utilities.formatDate(date, tz, 'MM');
  const mmm = Utilities.formatDate(date, tz, 'MMM');
  return yyyy + '-' + mm + ' NOTES ' + mmm + ' Director Team Meetings';
}

/**
 * @param {Date} targetDate
 * @return {{date: Date, devotions: string, focus: string, topicLeader: string}}
 */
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

/**
 * Fills one week block: H1 date and two "coming up" H2 sections.
 *
 * @param {GoogleAppsScript.Document.Body} body
 * @param {Date} meetingTuesday Header / main meeting date
 * @param {number} startChildIndex First child index of the block (inclusive)
 * @param {number} endChildIndex Last child index of the block (inclusive)
 */
function fillWeekBlock(body, meetingTuesday, startChildIndex, endChildIndex) {
  progress_('fillWeekBlock', 'range ' + startChildIndex + '–' + endChildIndex);
  const tz = Session.getScriptTimeZone();
  const headerText = Utilities.formatDate(
    meetingTuesday,
    tz,
    CONFIG.DATE_FORMAT_HEADER
  );

  progress_('fillWeekBlock', 'Heading 1 → ' + headerText);
  replaceHeading1Placeholder_(body, startChildIndex, endChildIndex, headerText);

  const nextWeekDate = addDays_(meetingTuesday, 7);
  const twoWeeksDate = addDays_(meetingTuesday, 14);
  progress_('fillWeekBlock', 'Sheet lookup +7 ' + formatDateKey_(nextWeekDate));
  const nextWeekRow = getScheduleRowForDate(nextWeekDate);
  progress_('fillWeekBlock', 'Sheet lookup +14 ' + formatDateKey_(twoWeeksDate));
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

/**
 * Copies all top-level children from the template into targetBody at insertIndex.
 *
 * @param {GoogleAppsScript.Document.Body} targetBody
 * @param {number} insertIndex
 * @return {number} Number of children inserted
 */
function copyTemplateBlockIntoBody(targetBody, insertIndex) {
  const templateBody = DocumentApp.openById(CONFIG.TEMPLATE_DOC_ID).getBody();
  const numChildren = templateBody.getNumChildren();
  progress_('copyTemplate', numChildren + ' template children → index ' + insertIndex);
  for (let i = 0; i < numChildren; i++) {
    const child = templateBody.getChild(i);
    copyElementIntoBody_(child, targetBody, insertIndex + i, {
      templateChildIndex: i,
      targetIndex: insertIndex + i,
    });
  }
  return numChildren;
}

// --- Progress / debug ---

/**
 * Logs and optionally toasts a progress step. Updates _lastProgressStep_ for error reports.
 *
 * @param {string} step Short step name (toast title)
 * @param {string=} detail Optional detail (toast body / log suffix)
 * @param {{logOnly?: boolean}=} options logOnly: true → Logger only (no toast)
 */
function progress_(step, detail, options) {
  const opts = options || {};
  _lastProgressStep_ = detail ? step + ' | ' + detail : step;
  const line = _lastProgressStep_;
  Logger.log('[Director notes] ' + line);
  if (!CONFIG.DEBUG_PROGRESS || opts.logOnly) {
    return;
  }
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) {
      ss.toast(detail || step, step, 4);
    }
  } catch (e) {
    Logger.log('[Director notes] toast failed: ' + e.message);
  }
}

/**
 * @param {string} jobName
 * @param {function(): void} fn
 */
function runWithProgress_(jobName, fn) {
  _lastProgressStep_ = jobName + ' | Starting';
  Logger.log('[Director notes] === ' + jobName + ' START ===');
  try {
    progress_(jobName, 'Starting');
    fn();
    progress_(jobName, 'Finished OK');
    Logger.log('[Director notes] === ' + jobName + ' OK ===');
  } catch (err) {
    const errMsg = err.message || String(err);
    Logger.log('[Director notes] === ' + jobName + ' FAILED ===');
    Logger.log('[Director notes] Failed at: ' + _lastProgressStep_);
    Logger.log('[Director notes] ' + errMsg);
    if (err.stack) {
      Logger.log(err.stack);
    }
    try {
      SpreadsheetApp.getUi().alert(
        jobName +
          ' failed\n\nStep: ' +
          _lastProgressStep_ +
          '\n\n' +
          errMsg +
          '\n\nSee Extensions → Apps Script → Executions for full log.'
      );
    } catch (uiErr) {
      Logger.log('[Director notes] alert failed: ' + uiErr.message);
    }
    throw err;
  }
}

/**
 * Google Docs rejects insertParagraph/insertListItem with empty string.
 *
 * @param {string} raw
 * @return {string}
 */
function textForInsert_(raw) {
  const t = raw == null ? '' : String(raw);
  const trimmed = t.replace(/\n$/, '').trim();
  if (trimmed.length === 0) {
    return '\u00A0';
  }
  return t;
}

/**
 * Copies inline formatting (bold, links, font, etc.) from a paragraph or list item.
 *
 * @param {GoogleAppsScript.Document.Paragraph|GoogleAppsScript.Document.ListItem} src
 * @param {GoogleAppsScript.Document.Paragraph|GoogleAppsScript.Document.ListItem} dest
 */
function copyTextWithFormatting_(src, dest) {
  src.editAsText().copy(dest.editAsText());
}

/**
 * 1-based index of the last character before a paragraph's trailing newline.
 *
 * @param {string} paragraphText
 * @return {number}
 */
function paragraphContentEndIndex_(paragraphText) {
  if (!paragraphText || paragraphText.length === 0) {
    return 1;
  }
  if (paragraphText.charAt(paragraphText.length - 1) === '\n') {
    return Math.max(1, paragraphText.length - 1);
  }
  return paragraphText.length;
}

/**
 * Replaces only the value after a label, preserving label styling and links.
 *
 * @param {GoogleAppsScript.Document.Paragraph} para
 * @param {string} label
 * @param {string} value
 * @return {boolean}
 */
function fillLabelInParagraph_(para, label, value) {
  const text = para.editAsText();
  const content = text.getText();
  if (content.toLowerCase().indexOf(label.toLowerCase()) === -1) {
    return false;
  }
  const escaped = label.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const re = new RegExp('^(\\s*' + escaped + '\\s*:?\\s*)(.*)$', 'i');
  const match = content.replace(/\n$/, '').match(re);
  if (!match) {
    return false;
  }
  const prefixLen = match[1].length;
  const lineEnd = paragraphContentEndIndex_(content);
  if (prefixLen < lineEnd) {
    text.deleteText(prefixLen + 1, lineEnd);
  }
  const insertValue = (value || '').trim() || '\u00A0';
  text.insertText(prefixLen + 1, insertValue);
  return true;
}

/**
 * Replaces all paragraph content while keeping paragraph-level heading/alignment.
 *
 * @param {GoogleAppsScript.Document.Paragraph} para
 * @param {string} newText
 */
function replaceParagraphContent_(para, newText) {
  const text = para.editAsText();
  const content = text.getText();
  const end = paragraphContentEndIndex_(content);
  if (end >= 1) {
    text.deleteText(1, end);
  }
  text.insertText(1, textForInsert_(newText).replace(/\n$/, ''));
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

/**
 * @param {GoogleAppsScript.Document.Body} body
 * @return {number[]}
 */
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
  progress_('replaceHeading1', 'indices ' + startIndex + '–' + endIndex);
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
      replaceParagraphContent_(para, headerText);
      progress_('replaceHeading1', 'updated at child ' + i);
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
  progress_(
    'fillComingUp',
    h2TitleSubstring + ' → children ' + sectionRange.start + '–' + sectionRange.end
  );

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
    fillLabelInParagraph_(para, 'Date', dateStr);
    fillLabelInParagraph_(para, 'devotions', row.devotions);
    fillLabelInParagraph_(para, 'Focus', focusLine);
    progress_('fillComingUp', 'paragraph ' + i + ': ' + para.getText().substring(0, 60), {
      logOnly: true,
    });
  }
}

/**
 * @param {GoogleAppsScript.Document.Body} body
 * @param {number} blockStart
 * @param {number} blockEnd
 * @param {string} titleSubstring
 * @return {{start: number, end: number}|null}
 */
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

function buildFocusLine_(focus, topicLeader) {
  const f = (focus || '').trim();
  const t = (topicLeader || '').trim();
  if (f && t) {
    return f + ' — ' + t;
  }
  return f || t;
}

/**
 * @param {GoogleAppsScript.Document.Element} sourceChild
 * @param {GoogleAppsScript.Document.Body} targetBody
 * @param {number} index
 * @param {Object=} context Optional { templateChildIndex, targetIndex, tableRow, tableCol }
 */
function copyElementIntoBody_(sourceChild, targetBody, index, context) {
  const type = sourceChild.getType();
  const ctx = context || {};
  const loc =
    'target[' +
    index +
    ']' +
    (ctx.templateChildIndex != null ? ' template[' + ctx.templateChildIndex + ']' : '') +
    (ctx.tableRow != null ? ' cell[' + ctx.tableRow + ',' + ctx.tableCol + ']' : '');

  progress_('copyElement', loc + ' type=' + type, { logOnly: true });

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
      copyTableIntoBody_(sourceChild.asTable(), targetBody, index, ctx);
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
      progress_('copyElement', loc + ' skipped unsupported type', { logOnly: true });
      break;
  }
}

/**
 * @param {GoogleAppsScript.Document.Paragraph} src
 * @param {GoogleAppsScript.Document.Body} targetBody
 * @param {number} index
 * @param {string=} logLoc
 */
function copyFormattedParagraphAt_(src, targetBody, index, logLoc) {
  const raw = src.getText();
  if (raw.replace(/\n$/, '').trim().length === 0 && logLoc) {
    progress_('copyElement', logLoc + ' empty paragraph → formatted copy', { logOnly: true });
  }
  const dest = targetBody.insertParagraph(index, '\u00A0');
  dest.setHeading(src.getHeading());
  copyAttributes_(src, dest);
  copyTextWithFormatting_(src, dest);
}

/**
 * @param {GoogleAppsScript.Document.ListItem} src
 * @param {GoogleAppsScript.Document.Body} targetBody
 * @param {number} index
 * @param {string=} logLoc
 */
function copyFormattedListItemAt_(src, targetBody, index, logLoc) {
  const raw = src.getText();
  if (raw.replace(/\n$/, '').trim().length === 0 && logLoc) {
    progress_('copyElement', logLoc + ' empty list item → formatted copy', { logOnly: true });
  }
  const dest = targetBody.insertListItem(index, '\u00A0');
  dest.setGlyphType(src.getGlyphType());
  dest.setNestingLevel(src.getNestingLevel());
  copyAttributes_(src, dest);
  copyTextWithFormatting_(src, dest);
}

function copyTableIntoBody_(srcTable, targetBody, index, parentContext) {
  const numRows = srcTable.getNumRows();
  if (numRows === 0) {
    progress_('copyTable', 'skipped empty table', { logOnly: true });
    return;
  }
  const numCols = srcTable.getRow(0).getNumCells();
  progress_('copyTable', numRows + 'x' + numCols + ' at index ' + index);
  const emptyRows = [];
  for (let r = 0; r < numRows; r++) {
    emptyRows.push(Array(numCols).fill('\u00A0'));
  }
  const table = targetBody.insertTable(index, emptyRows);
  copyAttributes_(srcTable, table);

  for (let r = 0; r < numRows; r++) {
    for (let c = 0; c < numCols; c++) {
      const srcCell = srcTable.getCell(r, c);
      const destCell = table.getCell(r, c);
      copyAttributes_(srcCell, destCell);
      copyFormattedCellContent_(srcCell, destCell, r, c);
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

/**
 * @param {*} cell
 * @return {Date|null}
 */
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