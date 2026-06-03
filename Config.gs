/**
 * Configuration for Director Team Meeting Notes automation.
 * Adjust column indices and heading strings after verifying your template and spreadsheet.
 */
const CONFIG = {
  TEMPLATE_DOC_ID: '1GBypJzC1BAINyjNDckuaaabKps89uN_r_5t9NC-7JH8',
  SCHEDULE_SPREADSHEET_ID: '1YQjHAIewQOXo6OdqRyoieoI4Ykntn6ixPuWSlq2lmiw',
  /** Leave empty to use the first sheet in the schedule spreadsheet. */
  SCHEDULE_SHEET_NAME: '',
  /** Drive folder ID where monthly notes documents are created/stored. */
  OUTPUT_FOLDER_ID: 'PASTE_DRIVE_FOLDER_ID',

  /** 0-based column indices on the schedule sheet (default: A–D). */
  COL_DATE: 0,
  COL_DEVOTIONS: 1,
  COL_FOCUS: 2,
  COL_TOPIC_LEADER: 3,

  /** Placeholder text in template Heading 1 (replaced with meeting date). */
  HEADER_PLACEHOLDER: 'DATE',

  /** Heading 2 section titles (case-insensitive substring match). */
  H2_NEXT_WEEK: 'coming up next week',
  H2_TWO_WEEKS: 'coming up the upper week',

  DATE_FORMAT_HEADER: 'EEEE, MMMM d, yyyy',
  DATE_FORMAT_INLINE: 'M/d/yyyy',
  DATE_COMPARE_KEY: 'yyyy-MM-dd',

  /**
   * When true, the most recent week block is at the top of the document.
   * When false (default), newest week is at the bottom; new weeks insert before the last H1.
   */
  WEEKS_NEWEST_AT_TOP: false,
};
