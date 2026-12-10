# Director Team Meeting Notes (Google Apps Script)

Automates weekly Director Team meeting notes from a Google Doc template and a schedule spreadsheet.

- **Template:** [TEMPLATE-Director Team Mtg notes](https://docs.google.com/document/d/1GBypJzC1BAINyjNDckuaaabKps89uN_r_5t9NC-7JH8/edit)
- **Schedule:** [Spreadsheet](https://docs.google.com/spreadsheets/d/1YQjHAIewQOXo6OdqRyoieoI4Ykntn6ixPuWSlq2lmiw/edit?gid=0#gid=0)

## Setup

1. Open the schedule spreadsheet → **Extensions** → **Apps Script**.
2. Add project files (or paste contents):
   - `Config.gs`
   - `Code.gs`
   - `appsscript.json` (merge into the project manifest if one already exists)
3. In `Config.gs`, set `OUTPUT_FOLDER_ID` to the Drive folder where monthly docs should live (from the folder URL: `https://drive.google.com/drive/folders/FOLDER_ID`).
4. Confirm column indices match your sheet (default: **A** = date, **B** = weekly topic, **C** = devotions, **D** = topic leader, **E** = focus, **F** = notes).
5. Save, reload the spreadsheet, and approve permissions when prompted.

## Menu

After reload, use **Director notes**:

| Menu item | When to use |
|-----------|-------------|
| **Create monthly notes doc** | Start **next** month’s file. The block is that month’s **first Tuesday**, so this works from week 1 of the current month — you do not have to wait until the last week. |
| **Create monthly notes doc for a date…** | Start a specific month. Enter any day in that month as `yyyy-mm-dd` (example: `2026-04-01`). The file is named for that month and starts with its first Tuesday. |
| **Add this week to monthly doc** | Add another Tuesday’s block to the current month’s file |

Output file name pattern: `yyyy-mm NOTES Mmm Director Team Meetings` (e.g. `2026-06 NOTES Jun Director Team Meetings`).

## What the script does

1. **Clones Template Layout:** Uses high-fidelity element cloning to perfectly preserve your template's table widths, structural indentations, and text styles.
2. **Fills Document Content:**
   - **Heading 1** — Replaces placeholder `DATE` with the meeting Tuesday on the **left** and the **weekly topic** from column B on the **far right** (tab-aligned). **Create monthly notes doc** uses the first Tuesday of next month (or of the month you type). **Add this week** uses the upcoming Tuesday; if run on a Tuesday, that date rolls forward 7 days.
   - **Coming up next week** (Heading 2) — Uses schedule row for meeting date **+ 7 days**.
   - **Coming up the upper week** (Heading 2) — Uses schedule row for meeting date **+ 14 days**.
   - Within each “coming up” section, inline labels for `Date`, `devotions`, and `Focus` are dynamically populated.
3. **Hyperlinks Spreadsheet:** Turns the relevant date cell in your Schedule Spreadsheet into a clickable link pointing directly to the generated monthly Google Doc.
4. **Drafts Email Reminder:** Generates an email draft in Gmail containing the meeting details, doc links, and extracts the text from the previous week's **Summary of Strategic Discussions** (automatically looking back to previous monthly documents if crossing a month boundary, and stripping bullet formatting for clean email text).

## Template checklist

Verify your template matches these expectations (edit `Config.gs` strings if not):

- [ ] Heading 1 text is exactly `DATE` (before fill; script adds tab + weekly topic from column B on the right)
- [ ] Heading 2 includes `coming up next week`
- [ ] Heading 2 includes `coming up the upper week`
- [ ] Body lines include the words `Date`, `devotions`, and `Focus` (optional colon after each)
- [ ] Previous week blocks contain a Heading 2 titled exactly `Summary of Strategic Discussions` (if you want this extracted into your email drafts)

## Week order in the monthly doc

Weeks are newest-first: the most recent Tuesday is at the top. **Add this week** does not assume the file is already sorted. It reads the date at the start of each Heading 1 (the weekly topic after the tab is ignored), finds the latest heading that is still before the new meeting, and inserts the new block immediately above that week. A week older than everything already in the file is placed at the bottom.

The reminder email’s previous-week summary is found the same way: match that Tuesday’s Heading 1 by date, then take the **Summary of Strategic Discussions** section inside that block only.

## Manual test plan

1. Use a test Drive folder ID in `Config.gs`.
2. Run **Create monthly notes doc** in week 1 of the current month — confirm the file is **next** month and the Heading 1 date is that month’s first Tuesday.
3. Run **Create monthly notes doc for a date…** with `yyyy-mm-dd` (and once with an invalid value) — confirm the named month is created, and a bad date is rejected.
4. Check the **Schedule Spreadsheet** to ensure the date cell now hyperlinks to the new document.
5. Check your **Gmail Drafts** to ensure the reminder email was created with the correct dates, focus details, and the extracted summary block.
6. Run **Add this week to monthly doc** twice — confirm a second block appears above the first and dates advance appropriately.
7. Run **Create monthly notes doc** again in the same month — should alert that next month’s file already exists.

## Troubleshooting

| Issue | Fix |
|-------|-----|
| `Set CONFIG.OUTPUT_FOLDER_ID` | Paste a real folder ID in `Config.gs` |
| `No schedule row found for …` | Ensure the sheet has a row whose date column matches that Tuesday (midnight-normalized) |
| `Heading 2 section not found` | Update `H2_NEXT_WEEK` / `H2_TWO_WEEKS` in `Config.gs` to match template wording |
| Wrong column data | Adjust `COL_DATE`, `COL_WEEKLY_TOPIC`, `COL_DEVOTIONS`, etc. in `Config.gs` |

## Time zone

Default script time zone in `appsscript.json` is `America/New_York`. Change it to match your locale if dates look off by one day.
