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
  OUTPUT_FOLDER_ID: '1AUex2eW_Mtuuzp5-3VRZvgJ88Y270L8o', 

  /**
   * Email address to send reminder to
   */
  REMINDER_EMAIL: 'Director Team SIL Nigeria <nrg_directors@groups.sil.org>',

  /** 0-based column indices on the schedule sheet (A=date, B=topic, C=devotions, D=leader, E=focus, F=notes). */
  COL_DATE: 0,          // Column A
  COL_WEEKLY_TOPIC: 1,  // Column B — weekly topic (Heading 1, right side)
  COL_DEVOTIONS: 2,     // Column C (Director C)
  COL_TOPIC_LEADER: 3,  // Column D
  COL_FOCUS: 4,         // Column E
  COL_WEEK_NOTES: 5,    // Column F — Notes/Important Events in the week

  /** Placeholder text in template Heading 1 (replaced with meeting date). */
  HEADER_PLACEHOLDER: 'DATE',

  /** Heading 2 section titles (case-insensitive substring match). */
  H2_NEXT_WEEK: 'Coming Up Next Week',
  H2_TWO_WEEKS: 'Coming Up the Upper Week',

  DATE_FORMAT_HEADER: 'EEEE, MMMM d, yyyy',
  DATE_FORMAT_INLINE: 'M/d/yyyy',
  DATE_COMPARE_KEY: 'yyyy-MM-dd',

  /**
   * When true, the most recent week block is at the top of the document.
   * When false (default), newest week is at the bottom; new weeks insert before the last H1.
   */
  WEEKS_NEWEST_AT_TOP: false,
};