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
4. Confirm column indices match your sheet (default: **A** = date, **C** = devotions, **D** = topic leader, **E** = focus, **F** = notes/events).
5. Save, reload the spreadsheet, and approve permissions when prompted.

## Menu

After reload, use **Director notes**:

| Menu item | When to use |
|-----------|-------------|
| **Create monthly notes doc** | Start a new month (copies template into the output folder) |
| **Add this week to monthly doc** | Add another Tuesday’s block to the current month’s file |

Output file name pattern: `yyyy-mm NOTES Mmm Director Team Meetings` (e.g. `2026-06 NOTES Jun Director Team Meetings`).

## Formatting

When adding a week, the script copies template content with **attribute-by-attribute text copying** so inline styles, links, and paragraph headings/alignment are preserved. Filling **Date** and **devotions** only replaces the text *after* each label. **Focus** adds column E (and topic leader from D), then column F in parentheses with **rich text from the sheet** (bold, colors, hyperlinks).

**Create monthly** uses Drive `makeCopy`, which keeps the full template formatting; only the DATE heading and “coming up” fields are updated.

## What the script fills

1. **Heading 1** — Replaces placeholder `DATE` with the next Tuesday (if today is Tuesday, uses today).
2. **Coming up next week** (Heading 2) — Uses schedule row for meeting date **+ 7 days**.
3. **Coming up the upper week** (Heading 2) — Uses schedule row for meeting date **+ 14 days**.

Within each “coming up” section, normal paragraphs containing these labels are filled:

- `Date` → inline date (`M/d/yyyy`)
- `devotions` → devotions leader from the sheet
- `Focus` → focus (column E) and topic leader (column D), then column F in parentheses with **links and formatting** copied from the sheet (e.g. `Budget — Jane ([event details with links])`)

## Template checklist

Verify your template matches these expectations (edit `Config.gs` strings if not):

- [ ] Heading 1 text is exactly `DATE` (before fill)
- [ ] Heading 2 includes `coming up next week`
- [ ] Heading 2 includes `coming up the upper week`
- [ ] Body lines include the words `Date`, `devotions`, and `Focus` (optional colon after each)

## Week order in the monthly doc

By default (`WEEKS_NEWEST_AT_TOP: false`), each new week is inserted **above** the previous week’s Heading 1 (newest near the top). Set `WEEKS_NEWEST_AT_TOP: true` in `Config.gs` if your document stacks weeks the other way.

## Manual test plan

1. Use a test Drive folder ID in `Config.gs`.
2. Run **Create monthly notes doc** — confirm file name, H1 date, and +7 / +14 day sections match the spreadsheet.
3. Run **Add this week to monthly doc** twice — confirm a second block appears above the first and dates advance.
4. Run **Create monthly notes doc** again for the same month — should alert that the file already exists.

## Debugging progress

Set `DEBUG_PROGRESS: true` in `Config.gs` (default) to:

- Show **toasts** for major steps (create, copy template, fill sections, sheet lookups)
- Write **every step** to the Apps Script log (`Logger.log`), including each copied template element

On failure, an alert shows the **last step** (e.g. `copyElement | target[12] template[3] type=PARAGRAPH`). Open **Extensions → Apps Script → Executions** for the full log.

Set `DEBUG_PROGRESS: false` when finished debugging.

### `Cannot insert an empty text element`

Blank lines in the template are copied using a non-breaking space (`\u00A0`) so Google Docs accepts them. If this error persists, check the execution log for the last `copyElement` / `copyCell` line before the failure.

## Troubleshooting

| Issue | Fix |
|-------|-----|
| `Set CONFIG.OUTPUT_FOLDER_ID` | Paste a real folder ID in `Config.gs` |
| `No schedule row found for …` | Ensure the sheet has a row whose date column matches that Tuesday (midnight-normalized) |
| `Heading 2 section not found` | Update `H2_NEXT_WEEK` / `H2_TWO_WEEKS` in `Config.gs` to match template wording |
| Wrong column data | Adjust `COL_DATE`, `COL_DEVOTIONS`, etc. in `Config.gs` |
| Empty text element on copy | Update `Code.gs` (uses `textForInsert_`); see execution log for index |

## Time zone

Default script time zone in `appsscript.json` is `America/New_York`. Change it to match your locale if dates look off by one day.
