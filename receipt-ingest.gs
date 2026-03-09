/** ============ CONFIG VIA SCRIPT PROPERTIES ============
 * In Project Settings → Script properties, set:
 *   GEMINI_API_KEY       (from AI Studio)
 *   RECEIPTS_FOLDER_ID   (Drive folder ID)
 *   SHEET_ID             (this spreadsheet ID)
 * ===================================================== */

const ALLOWED_MIME = new Set([
  'image/jpeg','image/png','image/heic','image/heif','application/pdf'
]);
const MAX_FILE_MB = 15; // skip very large PDFs/images to avoid timeouts

/** MAIN: scan folder → process each → write rows → move to /Processed */
function runReceiptIngest() {
  try {
    Logger.log('=== Starting Receipt Ingest Process ===');

    const props = PropertiesService.getScriptProperties();
    const key   = mustProp_(props, 'GEMINI_API_KEY');
    const fId   = mustProp_(props, 'RECEIPTS_FOLDER_ID');
    const sId   = mustProp_(props, 'SHEET_ID');

    Logger.log(`Using folder ID: ${fId}`);
    Logger.log(`Using sheet ID: ${sId}`);

    // Test folder access
    let folder;
    try {
      folder = DriveApp.getFolderById(fId);
      Logger.log(`Successfully accessed folder: ${folder.getName()}`);
    } catch (e) {
      throw new Error(`Cannot access folder with ID ${fId}: ${e.message}`);
    }

    // Test spreadsheet access
    try {
      const ss = SpreadsheetApp.openById(sId);
      Logger.log(`Successfully accessed spreadsheet: ${ss.getName()}`);
    } catch (e) {
      throw new Error(`Cannot access spreadsheet with ID ${sId}: ${e.message}`);
    }

    const files = listEligibleFiles_(folder);
    Logger.log(`Found ${files.length} eligible files`);

    if (files.length === 0) {
      Logger.log('No files to process');
      return;
    }

    let processedCount = 0;
    let errorCount = 0;

    files.forEach((file, index) => {
      try {
        Logger.log(`Processing file ${index + 1}/${files.length}: ${file.getName()}`);
        processOneFile_(file, key, sId);
        moveToProcessed_(file);
        processedCount++;
        Logger.log(`Successfully processed: ${file.getName()}`);
      } catch (e) {
        Logger.log(`ERROR on ${file.getName()}: ${e.message}`);
        Logger.log(`Stack trace: ${e.stack}`);
        errorCount++;
        // Still move it so the loop doesn't repeat forever
        try {
          moveToProcessed_(file);
        } catch (moveError) {
          Logger.log(`Failed to move file ${file.getName()} to processed folder: ${moveError.message}`);
        }
      }
    });

    Logger.log(`=== Process Complete ===`);
    Logger.log(`Successfully processed: ${processedCount} files`);
    Logger.log(`Errors: ${errorCount} files`);

  } catch (e) {
    Logger.log(`FATAL ERROR in runReceiptIngest: ${e.message}`);
    Logger.log(`Stack trace: ${e.stack}`);
    throw e;
  }
}

/** Optional: install a time-based trigger (daily) */
function installDailyTrigger() {
  try {
    // Delete existing triggers
    const triggers = ScriptApp.getProjectTriggers();
    triggers.forEach(t => {
      if (t.getHandlerFunction() === 'runReceiptIngest') {
        ScriptApp.deleteTrigger(t);
      }
    });

    // Create new trigger for daily execution at 9:00 AM
    ScriptApp.newTrigger('runReceiptIngest')
      .timeBased()
      .everyDays(1)
      .atHour(9)
      .create();

    Logger.log('Successfully installed daily trigger (runs at 9:00 AM daily)');
  } catch (e) {
    Logger.log(`Error installing trigger: ${e.message}`);
    throw e;
  }
}

/** Alternative: install a time-based trigger (every 15 minutes) */
function installTriggerEvery15Min() {
  try {
    // Delete existing triggers
    const triggers = ScriptApp.getProjectTriggers();
    triggers.forEach(t => {
      if (t.getHandlerFunction() === 'runReceiptIngest') {
        ScriptApp.deleteTrigger(t);
      }
    });

    // Create new trigger
    ScriptApp.newTrigger('runReceiptIngest')
      .timeBased()
      .everyMinutes(15)
      .create();

    Logger.log('Successfully installed 15-minute trigger');
  } catch (e) {
    Logger.log(`Error installing trigger: ${e.message}`);
    throw e;
  }
}

/** ====== LIST ELIGIBLE FILES (not already in /Processed) ====== */
function listEligibleFiles_(folder) {
  try {
    Logger.log('Scanning folder for eligible files...');

    const processed = getOrCreateProcessedSubfolder_(folder);
    const processedIds = new Set();

    // Get list of already processed files
    const pf = processed.getFiles();
    while (pf.hasNext()) {
      const file = pf.next();
      processedIds.add(file.getId());
    }
    Logger.log(`Found ${processedIds.size} already processed files`);

    const out = [];
    const it = folder.getFiles();
    let totalFiles = 0;

    while (it.hasNext()) {
      const f = it.next();
      totalFiles++;

      // Skip if already processed
      if (processedIds.has(f.getId())) {
        Logger.log(`Skipping already processed: ${f.getName()}`);
        continue;
      }

      // Check MIME type
      const mt = f.getMimeType();
      if (!ALLOWED_MIME.has(mt)) {
        Logger.log(`Skipping ${f.getName()} (unsupported MIME type: ${mt})`);
        continue;
      }

      // Check file size
      const sizeMB = f.getSize() / (1024*1024);
      if (sizeMB > MAX_FILE_MB) {
        Logger.log(`Skipping ${f.getName()} (size ${sizeMB.toFixed(1)} MB > ${MAX_FILE_MB})`);
        continue;
      }

      Logger.log(`Eligible file: ${f.getName()} (${mt}, ${sizeMB.toFixed(1)} MB)`);
      out.push(f);
    }

    Logger.log(`Scanned ${totalFiles} total files, found ${out.length} eligible files`);
    return out;

  } catch (e) {
    Logger.log(`Error listing files: ${e.message}`);
    throw e;
  }
}

/** ====== PROCESS ONE FILE: try Gemini → write full; else minimal ====== */
function processOneFile_(file, geminiKey, sheetId) {
  Logger.log(`Processing: ${file.getName()} (${file.getMimeType()})`);

  try {
    const blob = file.getBlob();
    Logger.log(`File blob size: ${blob.getBytes().length} bytes`);

    const doc = extractWithGeminiStrict_(blob, geminiKey);
    Logger.log('Gemini extraction successful');
    Logger.log(`Extracted data: ${JSON.stringify(doc, null, 2)}`);

    const parsed = validateAndReconcile_(doc);
    Logger.log('Data validation successful');

    writeFullReceiptAndItems_(file, parsed, sheetId);
    Logger.log(`WROTE full receipt + ${parsed.items.length} items`);

  } catch (e) {
    Logger.log(`Gemini processing failed: ${e.message}`);
    Logger.log('Falling back to minimal receipt entry');
    writeMinimalReceipt_(file, sheetId, `GeminiError: ${e.message}`);
  }
}

/** ====== WRITE HELPERS ====== */
function writeMinimalReceipt_(file, sheetId, sourceNote) {
  try {
    Logger.log(`Writing minimal receipt for: ${file.getName()}`);

    const ss = SpreadsheetApp.openById(sheetId);
    const shR = ss.getSheetByName('Receipts');

    if (!shR) {
      throw new Error('Receipts sheet not found');
    }

    const row = [
      file.getId(),
      file.getName(),
      `https://drive.google.com/file/d/${file.getId()}/view`,
      'UNKNOWN',
      new Date(),
      null, null, null,
      sourceNote,
      new Date()
    ];

    shR.appendRow(row);
    Logger.log('Minimal receipt written successfully');

  } catch (e) {
    Logger.log(`Error writing minimal receipt: ${e.message}`);
    throw e;
  }
}

function writeFullReceiptAndItems_(file, parsed, sheetId) {
  try {
    Logger.log(`Writing full receipt for: ${file.getName()}`);

    const ss = SpreadsheetApp.openById(sheetId);
    const shR = ss.getSheetByName('Receipts');
    const shI = ss.getSheetByName('Items');

    if (!shR) throw new Error('Receipts sheet not found');
    if (!shI) throw new Error('Items sheet not found');

    // Write receipt row
    const receiptRow = [
      file.getId(),
      file.getName(),
      `https://drive.google.com/file/d/${file.getId()}/view`,
      parsed.merchant,
      parsed.txn_date,
      toNumber_(parsed.subtotal),
      toNumber_(parsed.tax),
      toNumber_(parsed.total),
      'Gemini',
      new Date()
    ];

    shR.appendRow(receiptRow);
    Logger.log('Receipt row written successfully');

    // Write items if any
    if (parsed.items && parsed.items.length > 0) {
      Logger.log(`Preparing to write ${parsed.items.length} items to Items sheet`);
      Logger.log(`Items data: ${JSON.stringify(parsed.items, null, 2)}`);

      // Ensure purchase_date column exists (adds it if missing)
      const purchaseDateCol = ensureItemsPurchaseDateColumn_(shI);
      const purchaseDate = ymdToDate_(normalizeDate_(parsed.txn_date)) || new Date();

      const rows = parsed.items.map((it, idx) => {
        const row = [
          file.getId(),
          idx + 1,
          it.description || '',
          toNumber_(it.quantity),
          toNumber_(it.unit_price),
          toNumber_(it.discount),
          toNumber_(it.tax),
          toNumber_(it.amount),
          it.section || '',
          it.upc || '',
          it.category_guess || ''
        ];

        // Pad row to reach purchaseDateCol and set date
        while (row.length < purchaseDateCol) row.push('');
        row[purchaseDateCol - 1] = purchaseDate;

        Logger.log(`Item ${idx + 1} row: ${JSON.stringify(row)}`);
        return row;
      });

      Logger.log(`About to write ${rows.length} rows to Items sheet`);
      Logger.log(`Starting at row: ${shI.getLastRow() + 1}`);

      try {
        const startRow = shI.getLastRow() + 1;
        const width = rows[0].length;
        const range = shI.getRange(startRow, 1, rows.length, width);
        range.setValues(rows);

        shI.getRange(startRow, purchaseDateCol, rows.length, 1).setNumberFormat("yyyy-mm-dd");

        Logger.log(`Successfully wrote ${rows.length} item rows to Items sheet`);
        Logger.log(`Items sheet new last row: ${shI.getLastRow()}`);

      } catch (writeError) {
        Logger.log(`Error writing items to sheet: ${writeError.message}`);
        Logger.log(`Trying alternative method with appendRow...`);

        // Fallback: write items one by one
        rows.forEach((row, index) => {
          try {
            shI.appendRow(row);
            Logger.log(`Appended item ${index + 1} successfully`);
          } catch (appendError) {
            Logger.log(`Error appending item ${index + 1}: ${appendError.message}`);
          }
        });
      }
    } else {
      Logger.log('No items to write - parsed.items is empty or null');
      Logger.log(`parsed.items: ${JSON.stringify(parsed.items)}`);
    }

  } catch (e) {
    Logger.log(`Error writing full receipt: ${e.message}`);
    throw e;
  }
}

/** ====== DRIVE HELPERS (DriveApp only) ====== */
function getOrCreateProcessedSubfolder_(parent) {
  try {
    const it = parent.getFoldersByName('Processed');
    if (it.hasNext()) {
      const folder = it.next();
      Logger.log('Found existing Processed folder');
      return folder;
    } else {
      const folder = parent.createFolder('Processed');
      Logger.log('Created new Processed folder');
      return folder;
    }
  } catch (e) {
    Logger.log(`Error with Processed folder: ${e.message}`);
    throw e;
  }
}

function moveToProcessed_(file) {
  try {
    Logger.log(`Moving to processed: ${file.getName()}`);

    const parents = file.getParents();
    if (!parents.hasNext()) {
      Logger.log('File has no parent folder');
      return;
    }

    const parent = parents.next();
    const processed = getOrCreateProcessedSubfolder_(parent);

    processed.addFile(file);
    parent.removeFile(file);

    Logger.log(`Successfully moved ${file.getName()} to Processed folder`);

  } catch (e) {
    Logger.log(`Error moving file to processed: ${e.message}`);
    throw e;
  }
}

/** ====== GEMINI CALL (v1, camelCase) ====== */
function extractWithGeminiStrict_(blob, apiKey) {
  try {
    Logger.log('Starting Gemini API call...');

    const MODEL = 'models/gemini-2.0-flash';
    const url = `https://generativelanguage.googleapis.com/v1/${MODEL}:generateContent?key=${encodeURIComponent(apiKey)}`;

    const schema = {
      type: "object",
      properties: {
        merchant: { type: "string" },
        txn_date: { type: "string", description: "YYYY-MM-DD" },
        subtotal: { type: "number" },
        tax: { type: "number" },
        total: { type: "number" },
        items: {
          type: "array",
          items: {
            type: "object",
            properties: {
              description: { type: "string" },
              quantity: { type: "number" },
              unit_price: { type: "number" },
              discount: { type: "number" },
              tax: { type: "number" },
              amount: { type: "number" },
              upc: { type: "string" },
              section: { type: "string" },
              category_guess: { type: "string" }
            },
            required: ["description"]
          }
        }
      },
      required: ["merchant","txn_date","total","items"]
    };

    const systemPrompt = [
      "Extract itemized receipt data. Return ONLY minified JSON matching the schema.",
      "merchant uppercase; txn_date YYYY-MM-DD.",
      "Round numbers to 2 decimals. amount = quantity*unit_price - discount.",
      "Sum(items.amount)+tax = total (tiny rounding allowed)."
    ].join("\n");

    const payload = {
      contents: [{
        parts: [
          { text: systemPrompt + "\nSchema:\n" + JSON.stringify(schema) + "\nReturn JSON only." },
          { inlineData: { mimeType: blob.getContentType(), data: Utilities.base64Encode(blob.getBytes()) } }
        ]
      }]
    };

    Logger.log(`Sending request to Gemini API (${blob.getBytes().length} bytes)`);

    const res = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });

    const code = res.getResponseCode();
    const bodyText = res.getContentText();

    Logger.log(`Gemini API response code: ${code}`);

    if (code !== 200) {
      let msg = "unknown";
      try {
        const errorData = JSON.parse(bodyText);
        msg = errorData?.error?.message || bodyText;
        Logger.log(`Gemini API error details: ${JSON.stringify(errorData, null, 2)}`);
      } catch (_) {
        Logger.log(`Raw error response: ${bodyText}`);
      }
      throw new Error(`Gemini HTTP ${code}: ${msg}`);
    }

    const responseData = JSON.parse(bodyText);
    const text = responseData?.candidates?.[0]?.content?.parts?.[0]?.text || '';

    if (!text) {
      Logger.log(`No text in Gemini response: ${JSON.stringify(responseData, null, 2)}`);
      throw new Error("No JSON text in response");
    }

    Logger.log(`Gemini response text: ${text}`);

    // Clean markdown code blocks if present
    let cleanText = text.trim();
    if (cleanText.startsWith('```json')) {
      cleanText = cleanText.replace(/^```json\s*/, '').replace(/\s*```$/, '');
    } else if (cleanText.startsWith('```')) {
      cleanText = cleanText.replace(/^```\s*/, '').replace(/\s*```$/, '');
    }

    Logger.log(`Cleaned response text: ${cleanText}`);

    try {
      const result = JSON.parse(cleanText);
      Logger.log('Successfully parsed Gemini JSON response');
      return result;
    } catch (parseError) {
      Logger.log(`Failed to parse Gemini response as JSON: ${parseError.message}`);
      Logger.log(`Cleaned text: ${cleanText}`);
      throw new Error("Gemini returned non-JSON");
    }

  } catch (e) {
    Logger.log(`Gemini API error: ${e.message}`);
    throw e;
  }
}

/** ====== VALIDATION / NORMALIZE ====== */
function validateAndReconcile_(doc) {
  try {
    Logger.log('Validating and reconciling extracted data...');

    const out = {
      merchant: String(doc.merchant || 'UNKNOWN').trim().toUpperCase(),
      txn_date: normalizeDate_(doc.txn_date) || toYMD_(new Date()),
      subtotal: toNumber_(doc.subtotal),
      tax: toNumber_(doc.tax),
      total: toNumber_(doc.total),
      items: (doc.items || []).map(cleanItem_)
    };

    Logger.log(`Validated data: merchant=${out.merchant}, date=${out.txn_date}, total=${out.total}, items=${out.items.length}`);

    const itemsSum = out.items.reduce((s, it) => s + (toNumber_(it.amount) ??
      (toNumber_(it.quantity)*toNumber_(it.unit_price) - toNumber_(it.discount))), 0);
    const diff = round2_((out.total || 0) - (round2_(itemsSum) + round2_(out.tax || 0)));

    Logger.log(`Items sum: ${itemsSum}, Tax: ${out.tax}, Total: ${out.total}, Difference: ${diff}`);

    if (Math.abs(diff) >= 0.03) {
      Logger.log(`Adding adjustment item for difference: ${diff}`);
      out.items.push({
        description: "Adjustment", quantity: 1, unit_price: diff,
        discount: 0, tax: 0, amount: diff, upc: "", section: "ADJUSTMENT", category_guess: ""
      });
    }

    return out;

  } catch (e) {
    Logger.log(`Error validating data: ${e.message}`);
    throw e;
  }
}

function cleanItem_(it) {
  return {
    description: String(it.description || '').trim(),
    quantity: toNumber_(it.quantity) || 1,
    unit_price: toNumber_(it.unit_price) || null,
    discount: toNumber_(it.discount) || 0,
    tax: toNumber_(it.tax) || 0,
    amount: toNumber_(it.amount) || null,
    upc: it.upc ? String(it.upc) : '',
    section: it.section ? String(it.section) : '',
    category_guess: it.category_guess ? String(it.category_guess) : ''
  };
}

/** ====== UTILS ====== */
function mustProp_(props, key){
  const v = props.getProperty(key);
  if (!v) throw new Error(`Missing Script property: ${key}`);
  return v;
}

function toNumber_(x){
  if (x===null||x===undefined||x==='') return null;
  const n=Number(x);
  return isNaN(n)?null:n;
}

function round2_(n){
  return Math.round((n || 0) * 100)/100;
}

function normalizeDate_(s){
  if (!s) return null;
  if (/^\d{4}-\d{2}-\d{2}$/.test(String(s))) return String(s);
  const d = new Date(s);
  if (isNaN(d)) return null;
  return toYMD_(d);
}

function toYMD_(d){
  const y=d.getFullYear(), m=('0'+(d.getMonth()+1)).slice(-2), day=('0'+d.getDate()).slice(-2);
  return `${y}-${m}-${day}`;
}

/** Ensure Items sheet has purchase_date column, return its 1-based index */
function ensureItemsPurchaseDateColumn_(shI) {
  const headerRow = 1;
  const lastCol = Math.max(shI.getLastColumn(), 1);
  const headers = shI.getRange(headerRow, 1, 1, lastCol).getValues()[0]
    .map(h => String(h || '').trim().toLowerCase());

  let idx = headers.indexOf('purchase_date');
  if (idx !== -1) return idx + 1;

  const col = lastCol + 1;
  shI.getRange(headerRow, col).setValue('purchase_date');
  return col;
}

/** Convert YYYY-MM-DD to a real Date object for Sheets */
function ymdToDate_(ymd) {
  if (!ymd || !/^\d{4}-\d{2}-\d{2}$/.test(String(ymd))) return null;
  const [y, m, d] = String(ymd).split('-').map(Number);
  return new Date(y, m - 1, d);
}

/** ====== DIAGNOSTIC HELPERS ====== */
function testListFolderFiles() {
  try {
    Logger.log('=== Testing Folder Access ===');
    const props = PropertiesService.getScriptProperties();
    const folderId = props.getProperty('RECEIPTS_FOLDER_ID');

    if (!folderId) {
      Logger.log('ERROR: RECEIPTS_FOLDER_ID not set in script properties');
      return;
    }

    const folder = DriveApp.getFolderById(folderId);
    Logger.log(`Successfully accessed folder: ${folder.getName()}`);

    const files = folder.getFiles();
    let n=0;
    while (files.hasNext()) {
      const f = files.next();
      Logger.log(`Found: ${f.getName()} (${f.getMimeType()}, ${(f.getSize()/1024/1024).toFixed(1)} MB)`);
      n++;
    }
    Logger.log(`Total files: ${n}`);

  } catch (e) {
    Logger.log(`ERROR in testListFolderFiles: ${e.message}`);
  }
}

function testWriteToSheet() {
  try {
    Logger.log('=== Testing Sheet Access ===');
    const props = PropertiesService.getScriptProperties();
    const sheetId = props.getProperty('SHEET_ID');

    if (!sheetId) {
      Logger.log('ERROR: SHEET_ID not set in script properties');
      return;
    }

    const ss = SpreadsheetApp.openById(sheetId);
    Logger.log(`Successfully accessed spreadsheet: ${ss.getName()}`);

    const shR = ss.getSheetByName('Receipts');
    if (!shR) {
      Logger.log('ERROR: Receipts sheet not found');
      return;
    }

    shR.appendRow(['TEST_FILE_ID','test.pdf','https://drive/file','TEST-MERCHANT','2025-01-17',10.00,0.80,10.80,'ManualTest',new Date()]);
    Logger.log('Successfully wrote test row to Receipts sheet');

  } catch (e) {
    Logger.log(`ERROR in testWriteToSheet: ${e.message}`);
  }
}

function testGeminiAPI() {
  try {
    Logger.log('=== Testing Gemini API ===');
    const props = PropertiesService.getScriptProperties();
    const apiKey = props.getProperty('GEMINI_API_KEY');

    if (!apiKey) {
      Logger.log('ERROR: GEMINI_API_KEY not set in script properties');
      return;
    }

    const testBlob = Utilities.newBlob('test image data', 'image/jpeg');

    try {
      const result = extractWithGeminiStrict_(testBlob, apiKey);
      Logger.log('Gemini API test successful');
      Logger.log(`Test result: ${JSON.stringify(result, null, 2)}`);
    } catch (e) {
      Logger.log(`Gemini API test failed: ${e.message}`);
    }

  } catch (e) {
    Logger.log(`ERROR in testGeminiAPI: ${e.message}`);
  }
}

function runAllTests() {
  Logger.log('=== Running All Diagnostic Tests ===');
  testListFolderFiles();
  testWriteToSheet();
  testGeminiAPI();
  testItemsSheet();
  Logger.log('=== All Tests Complete ===');
}

function testItemsSheet() {
  try {
    Logger.log('=== Testing Items Sheet ===');
    const props = PropertiesService.getScriptProperties();
    const sheetId = props.getProperty('SHEET_ID');

    if (!sheetId) {
      Logger.log('ERROR: SHEET_ID not set in script properties');
      return;
    }

    const ss = SpreadsheetApp.openById(sheetId);
    Logger.log(`Successfully accessed spreadsheet: ${ss.getName()}`);

    const shI = ss.getSheetByName('Items');
    if (!shI) {
      Logger.log('ERROR: Items sheet not found');
      return;
    }

    Logger.log(`Items sheet found. Current last row: ${shI.getLastRow()}`);

    const purchaseDateCol = ensureItemsPurchaseDateColumn_(shI);

    const testItem = [
      'TEST_FILE_ID', 1, 'Test Item Description', 2, 5.50, 0, 0, 11.00,
      'Test Section', 'TEST_UPC', 'Test Category'
    ];
    while (testItem.length < purchaseDateCol) testItem.push('');
    testItem[purchaseDateCol - 1] = new Date(2025, 0, 17);

    shI.appendRow(testItem);
    Logger.log('Successfully wrote test item to Items sheet');

  } catch (e) {
    Logger.log(`ERROR in testItemsSheet: ${e.message}`);
  }
}

function debugItemsWriting() {
  try {
    Logger.log('=== Debugging Items Writing ===');
    const props = PropertiesService.getScriptProperties();
    const sheetId = props.getProperty('SHEET_ID');
    const ss = SpreadsheetApp.openById(sheetId);
    const shI = ss.getSheetByName('Items');

    Logger.log(`Items sheet last row: ${shI.getLastRow()}`);
    Logger.log(`Items sheet last column: ${shI.getLastColumn()}`);

    if (shI.getLastRow() > 0) {
      const data = shI.getDataRange().getValues();
      Logger.log(`Items sheet has ${data.length} rows of data`);
      Logger.log(`First few rows: ${JSON.stringify(data.slice(0, 3), null, 2)}`);
    } else {
      Logger.log('Items sheet is empty');
    }

  } catch (e) {
    Logger.log(`ERROR in debugItemsWriting: ${e.message}`);
  }
}

function testGeminiWithRealFile() {
  try {
    Logger.log('=== Testing Gemini with Real File ===');
    const props = PropertiesService.getScriptProperties();
    const folderId = props.getProperty('RECEIPTS_FOLDER_ID');
    const apiKey = props.getProperty('GEMINI_API_KEY');

    if (!folderId || !apiKey) {
      Logger.log('ERROR: Missing required properties');
      return;
    }

    const folder = DriveApp.getFolderById(folderId);
    const files = folder.getFiles();

    if (!files.hasNext()) {
      Logger.log('No files found in folder');
      return;
    }

    const file = files.next();
    Logger.log(`Testing with file: ${file.getName()}`);

    const blob = file.getBlob();
    Logger.log(`File size: ${blob.getBytes().length} bytes`);

    const doc = extractWithGeminiStrict_(blob, apiKey);
    Logger.log(`Gemini extraction result: ${JSON.stringify(doc, null, 2)}`);

    const parsed = validateAndReconcile_(doc);
    Logger.log(`Parsed result: ${JSON.stringify(parsed, null, 2)}`);

  } catch (e) {
    Logger.log(`ERROR in testGeminiWithRealFile: ${e.message}`);
  }
}

function checkScriptProperties() {
  Logger.log('=== Checking Script Properties ===');
  const props = PropertiesService.getScriptProperties();
  const keys = ['GEMINI_API_KEY', 'RECEIPTS_FOLDER_ID', 'SHEET_ID'];

  keys.forEach(key => {
    const value = props.getProperty(key);
    if (value) {
      Logger.log(`✓ ${key}: Set (${value.length} characters)`);
    } else {
      Logger.log(`✗ ${key}: NOT SET`);
    }
  });
}

function quickItemsCheck() {
  try {
    Logger.log('=== Quick Items Check ===');
    const props = PropertiesService.getScriptProperties();
    const sheetId = props.getProperty('SHEET_ID');

    if (!sheetId) {
      Logger.log('ERROR: SHEET_ID not set');
      return;
    }

    const ss = SpreadsheetApp.openById(sheetId);
    const shI = ss.getSheetByName('Items');

    if (!shI) {
      Logger.log('ERROR: Items sheet not found');
      return;
    }

    Logger.log(`Items sheet found. Last row: ${shI.getLastRow()}`);

    if (shI.getLastRow() > 0) {
      const data = shI.getDataRange().getValues();
      Logger.log(`Items sheet has ${data.length} rows`);
      if (data.length > 1) {
        Logger.log(`Sample data: ${JSON.stringify(data[1], null, 2)}`);
      }
    } else {
      Logger.log('Items sheet is empty');
    }

  } catch (e) {
    Logger.log(`ERROR: ${e.message}`);
  }
}
