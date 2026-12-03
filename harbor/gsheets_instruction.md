<task_context>

## Important
- When completing spreadsheet tasks, strictly avoid altering any cells that already contain values unless explicitly instructed. Modify only the cells that are required for the task.
- You need to complete the instructions and ensure that the original formatting is preserved as much as possible.

## The spreadsheet
The spreadsheet is a Google Sheet. Its ID and URL are in {{sheet_info_path}}. Work on that Sheet directly through the Google Sheets API: every change is saved as you make it, and the Sheet as you leave it is your answer. There is no file to save or submit.

## Tools
- `gsheet info`: the Sheet's title and tabs
- `gsheet read "Sheet1!A1:H40" [--formulas]`: the non-empty cells of a range, with their formulas
- `gsheet write "Sheet1!B5" "=SUM(B1:B4)"` or `gsheet write --json cells.json`: enter values or formulas as typed
- `gsheet clear "Sheet1!B5:B9"`, `gsheet font-color "Sheet1!B5:B9" 0000FF`, `gsheet batch-update requests.json`
- Python 3 with `google-api-python-client`: `from gsheets.agent_cli import service, sheet_id` gives a signed-in Sheets API client and the Sheet's ID.
Credentials are already set up; the Sheet is the only file you can open.

</task_context>

<instructions>

## Task instructions
**Instruction:** {{instruction}}

## Spreadsheet
**Google Sheet:** {{sheet_info_path}}

</instructions>
