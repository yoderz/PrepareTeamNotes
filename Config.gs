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
  OUTPUT_FOLDER_ID: '1_GKJleu2phRspLmCWQQTBPI_cnD0rm_y', 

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

  /** Heading 2 whose body is copied into the reminder email from the previous week. */
  H2_SUMMARY: 'Summary of Strategic Discussions',
};