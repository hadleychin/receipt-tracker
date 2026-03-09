# Receipt Tracker

A Google Apps Script automation that processes receipt images and PDFs using the Gemini API, extracts itemized data, and logs everything to a Google Sheet. Drop a receipt in a Drive folder and it handles the rest.

## Why I Built This

I wanted to track grocery prices over time, not just total spending. Knowing that I spent $200 at Safeway last month doesn't tell me whether chicken is cheaper at Costco or whether prices on staples are creeping up.

The problem with doing this manually is that it takes too long to be sustainable. So I automated it: scan a receipt, drop it in a folder, and the script pulls out every line item, categorizes it, and adds it to a spreadsheet with the purchase date. Over time that data becomes genuinely useful for budgeting decisions.

## How It Works

1. Drop receipt images (JPEG, PNG, HEIC, HEIF) or PDFs into a designated Google Drive folder
2. The script runs on a schedule (or manually) and processes each new file
3. Each receipt is sent to the Gemini 2.0 Flash API, which extracts: merchant, date, subtotal, tax, total, and every line item with quantity, price, discount, and category
4. The extracted data is validated and written to two sheets: **Receipts** (one row per receipt) and **Items** (one row per line item)
5. Processed files are moved to a `/Processed` subfolder so they're never processed twice

## Setup

### Prerequisites

- A Google account with Drive and Sheets access
- A Gemini API key from [Google AI Studio](https://aistudio.google.com)

### Steps

1. Create a Google Sheet with two tabs: `Receipts` and `Items`
2. Create a Google Drive folder for incoming receipts
3. In Google Sheets, open **Extensions > Apps Script**
4. Paste the contents of `receipt-ingest.gs` into the script editor
5. In **Project Settings > Script properties**, add:
   - `GEMINI_API_KEY` - your Gemini API key
   - `RECEIPTS_FOLDER_ID` - the Drive folder ID (from the folder URL)
   - `SHEET_ID` - the spreadsheet ID (from the Sheets URL)
6. Run `checkScriptProperties` to verify everything is set
7. Run `runAllTests` to confirm access to the folder, sheet, and API
8. Run `installDailyTrigger` to schedule automatic daily processing

### Sheet structure

**Receipts tab** (auto-created columns):
`file_id | file_name | drive_link | merchant | txn_date | subtotal | tax | total | source | processed_at`

**Items tab** (auto-created columns):
`file_id | item_num | description | quantity | unit_price | discount | tax | amount | section | upc | category_guess | purchase_date`

## Tech

- Google Apps Script (JavaScript)
- Gemini 2.0 Flash API (vision + structured JSON extraction)
- Google Drive API (folder scanning, file management)
- Google Sheets API (data writing)

## Key Design Decisions

**Idempotent processing**: Processed files move to a `/Processed` subfolder. The script checks that folder before running so it never double-processes a receipt regardless of how many times it runs.

**Graceful fallback**: If Gemini fails to parse a receipt (blurry image, unusual format), the script writes a minimal row to the Receipts sheet with the error noted and still moves the file so the queue doesn't get stuck.

**Math validation**: After extraction, the script checks that `sum(items) + tax ≈ total`. If there's a discrepancy over $0.03 (usually a rounding difference), it adds an Adjustment line item so the totals always reconcile.

**No hardcoded secrets**: All credentials (API key, folder ID, sheet ID) are stored in Script Properties, not in the code.

## Diagnostic Functions

The script includes several helper functions for testing:

- `checkScriptProperties` - verify all required properties are set
- `testListFolderFiles` - confirm folder access and list contents
- `testWriteToSheet` - confirm sheet access with a test row
- `testGeminiAPI` - confirm API key works
- `runAllTests` - run all of the above at once
- `testGeminiWithRealFile` - process a single real file and log the output

## License

MIT
