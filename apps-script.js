// ═══════════════════════════════════════════════════════════════
// GRATITUDE APP — Google Apps Script (Backend API)
// ═══════════════════════════════════════════════════════════════
// SETUP INSTRUCTIONS:
// 1. Open your Google Sheet: https://docs.google.com/spreadsheets/d/1mn3zNSUVmCi-cQD1o1VjILCbknHEfqGUD73mb1qA0zU
// 2. Go to Extensions → Apps Script
// 3. Delete any existing code in Code.gs
// 4. Paste this ENTIRE file into Code.gs
// 5. Click the 💾 Save button
// 6. Click "Deploy" → "New deployment"
// 7. Click ⚙️ gear icon → select "Web app"
// 8. Set "Execute as" → "Me"
// 9. Set "Who has access" → "Anyone"
// 10. Click "Deploy"
// 11. Copy the Web app URL (looks like: https://script.google.com/macros/s/XXXXX/exec)
// 12. Paste that URL into the Gratitude app Settings → Google Sheets URL
// ═══════════════════════════════════════════════════════════════

const SHEET_ID = SpreadsheetApp.getActiveSpreadsheet().getId();

// Sheet names
const SHEETS = {
  ENTRIES: 'Entries',
  AFFIRMATIONS: 'Affirmations',
  VISION: 'VisionGoals',
  STREAK: 'Streak',
  LIKED: 'LikedAffirmations',
  SETTINGS: 'Settings',
};

// Headers for each sheet
const HEADERS = {
  ENTRIES: ['id', 'date', 'time', 'text', 'mood_emoji', 'mood_label', 'mood_color', 'prompt', 'photos'],
  AFFIRMATIONS: ['id', 'text', 'date'],
  VISION: ['id', 'text', 'catId', 'done', 'date'],
  STREAK: ['key', 'value'],
  LIKED: ['text'],
  SETTINGS: ['key', 'value'],
};

// ── Initialize sheets if they don't exist ──
function initSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  Object.keys(SHEETS).forEach(key => {
    const name = SHEETS[key];
    let sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
      // Add headers
      const headers = HEADERS[key];
      if (headers) {
        sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
        sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
        sheet.setFrozenRows(1);
      }
    }
  });
  
  // Remove default Sheet1 if exists and empty
  const sheet1 = ss.getSheetByName('Sheet1');
  if (sheet1 && ss.getSheets().length > 1) {
    try { ss.deleteSheet(sheet1); } catch(e) {}
  }
  
  return 'Sheets initialized!';
}

// ── GET handler ──
function doGet(e) {
  try {
    initSheets();
    const action = e.parameter.action || 'getAll';
    let result;
    
    switch(action) {
      case 'getAll':
        result = getAllData();
        break;
      case 'getEntries':
        result = getSheetData(SHEETS.ENTRIES);
        break;
      case 'getAffirmations':
        result = getSheetData(SHEETS.AFFIRMATIONS);
        break;
      case 'getVision':
        result = getSheetData(SHEETS.VISION);
        break;
      case 'getStreak':
        result = getKeyValueData(SHEETS.STREAK);
        break;
      case 'getLiked':
        result = getListData(SHEETS.LIKED);
        break;
      default:
        result = { error: 'Unknown action' };
    }
    
    return ContentService
      .createTextOutput(JSON.stringify({ success: true, data: result }))
      .setMimeType(ContentService.MimeType.JSON);
      
  } catch(err) {
    return ContentService
      .createTextOutput(JSON.stringify({ success: false, error: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ── POST handler ──
function doPost(e) {
  try {
    initSheets();
    const payload = JSON.parse(e.postData.contents);
    const action = payload.action;
    let result;
    
    switch(action) {
      // ── Journal Entries ──
      case 'addEntry':
        result = addEntry(payload.data);
        break;
      case 'deleteEntry':
        result = deleteRowById(SHEETS.ENTRIES, payload.id);
        break;
      case 'syncEntries':
        result = syncFullSheet(SHEETS.ENTRIES, HEADERS.ENTRIES, payload.data);
        break;
        
      // ── Custom Affirmations ──
      case 'addAffirmation':
        result = addAffirmation(payload.data);
        break;
      case 'deleteAffirmation':
        result = deleteRowById(SHEETS.AFFIRMATIONS, payload.id);
        break;
      case 'syncAffirmations':
        result = syncFullSheet(SHEETS.AFFIRMATIONS, HEADERS.AFFIRMATIONS, payload.data);
        break;
        
      // ── Liked Affirmations ──
      case 'syncLiked':
        result = syncListData(SHEETS.LIKED, payload.data);
        break;
        
      // ── Vision Goals ──
      case 'addGoal':
        result = addGoal(payload.data);
        break;
      case 'updateGoal':
        result = updateGoalDone(payload.id, payload.done);
        break;
      case 'deleteGoal':
        result = deleteRowById(SHEETS.VISION, payload.id);
        break;
      case 'syncVision':
        result = syncFullSheet(SHEETS.VISION, HEADERS.VISION, payload.data);
        break;
        
      // ── Streak ──
      case 'syncStreak':
        result = syncKeyValueData(SHEETS.STREAK, payload.data);
        break;
        
      // ── Full Sync ──
      case 'syncAll':
        result = syncAllData(payload.data);
        break;
        
      default:
        result = { error: 'Unknown action: ' + action };
    }
    
    return ContentService
      .createTextOutput(JSON.stringify({ success: true, data: result }))
      .setMimeType(ContentService.MimeType.JSON);
      
  } catch(err) {
    return ContentService
      .createTextOutput(JSON.stringify({ success: false, error: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ═══════════════════════════════════════════════════
// DATA OPERATIONS
// ═══════════════════════════════════════════════════

function getAllData() {
  return {
    entries: getSheetData(SHEETS.ENTRIES),
    affirmations: getSheetData(SHEETS.AFFIRMATIONS),
    vision: getSheetData(SHEETS.VISION),
    streak: getKeyValueData(SHEETS.STREAK),
    liked: getListData(SHEETS.LIKED),
  };
}

function getSheetData(sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];
  
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  
  const headers = data[0];
  const rows = [];
  for (let i = 1; i < data.length; i++) {
    const row = {};
    headers.forEach((h, j) => {
      row[h] = data[i][j];
    });
    rows.push(row);
  }
  return rows;
}

function getKeyValueData(sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return {};
  
  const data = sheet.getDataRange().getValues();
  const result = {};
  for (let i = 1; i < data.length; i++) {
    const key = data[i][0];
    let val = data[i][1];
    try { val = JSON.parse(val); } catch(e) {}
    result[key] = val;
  }
  return result;
}

function getListData(sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];
  
  const data = sheet.getDataRange().getValues();
  const items = [];
  for (let i = 1; i < data.length; i++) {
    if (data[i][0]) items.push(data[i][0]);
  }
  return items;
}

// ── Add operations ──

function addEntry(entry) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.ENTRIES);
  const photos = entry.photos ? JSON.stringify(entry.photos) : '[]';
  
  sheet.appendRow([
    entry.id || Date.now().toString(),
    entry.date,
    entry.time || '',
    entry.text,
    entry.mood ? entry.mood.emoji : '',
    entry.mood ? entry.mood.label : '',
    entry.mood ? entry.mood.color : '',
    entry.prompt || '',
    photos,
  ]);
  return { added: true };
}

function addAffirmation(aff) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.AFFIRMATIONS);
  sheet.appendRow([
    aff.id || Date.now().toString(),
    typeof aff === 'string' ? aff : (aff.text || ''),
    aff.date || new Date().toISOString().split('T')[0],
  ]);
  return { added: true };
}

function addGoal(goal) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.VISION);
  sheet.appendRow([
    goal.id || Date.now().toString(),
    goal.text,
    goal.catId,
    goal.done ? 'TRUE' : 'FALSE',
    goal.date || new Date().toISOString().split('T')[0],
  ]);
  return { added: true };
}

// ── Delete by ID ──

function deleteRowById(sheetName, id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return { deleted: false };
  
  const data = sheet.getDataRange().getValues();
  for (let i = data.length - 1; i >= 1; i--) {
    if (String(data[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      return { deleted: true };
    }
  }
  return { deleted: false };
}

// ── Update goal done status ──

function updateGoalDone(id, done) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS.VISION);
  if (!sheet) return { updated: false };
  
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) {
      sheet.getRange(i + 1, 4).setValue(done ? 'TRUE' : 'FALSE');
      return { updated: true };
    }
  }
  return { updated: false };
}

// ── Full sync operations (replace all data) ──

function syncFullSheet(sheetName, headers, dataArray) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return { synced: false };
  
  // Clear everything except headers
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.deleteRows(2, lastRow - 1);
  }
  
  if (!dataArray || dataArray.length === 0) return { synced: true, rows: 0 };
  
  // Write all rows
  const rows = dataArray.map(item => {
    return headers.map(h => {
      let val = item[h];
      if (val === undefined || val === null) val = '';
      if (typeof val === 'object') val = JSON.stringify(val);
      if (typeof val === 'boolean') val = val ? 'TRUE' : 'FALSE';
      return val;
    });
  });
  
  if (rows.length > 0) {
    sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
  }
  
  return { synced: true, rows: rows.length };
}

function syncKeyValueData(sheetName, dataObj) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return { synced: false };
  
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.deleteRows(2, lastRow - 1);
  }
  
  const entries = Object.entries(dataObj);
  if (entries.length > 0) {
    const rows = entries.map(([k, v]) => [k, typeof v === 'object' ? JSON.stringify(v) : String(v)]);
    sheet.getRange(2, 1, rows.length, 2).setValues(rows);
  }
  
  return { synced: true };
}

function syncListData(sheetName, list) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return { synced: false };
  
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.deleteRows(2, lastRow - 1);
  }
  
  if (list && list.length > 0) {
    const rows = list.map(item => [item]);
    sheet.getRange(2, 1, rows.length, 1).setValues(rows);
  }
  
  return { synced: true };
}

function syncAllData(data) {
  const results = {};
  
  if (data.entries) {
    // Convert entries for sheet format
    const formatted = data.entries.map(e => ({
      id: e.id,
      date: e.date,
      time: e.time || '',
      text: e.text,
      mood_emoji: e.mood ? e.mood.emoji : '',
      mood_label: e.mood ? e.mood.label : '',
      mood_color: e.mood ? e.mood.color : '',
      prompt: e.prompt || '',
      photos: e.photos ? JSON.stringify(e.photos) : '[]',
    }));
    results.entries = syncFullSheet(SHEETS.ENTRIES, HEADERS.ENTRIES, formatted);
  }
  
  if (data.affirmations) {
    const formatted = data.affirmations.map(a => ({
      id: a.id || Date.now().toString(),
      text: typeof a === 'string' ? a : (a.text || ''),
      date: a.date || '',
    }));
    results.affirmations = syncFullSheet(SHEETS.AFFIRMATIONS, HEADERS.AFFIRMATIONS, formatted);
  }
  
  if (data.vision) {
    const formatted = data.vision.map(g => ({
      id: g.id,
      text: g.text,
      catId: g.catId,
      done: g.done ? 'TRUE' : 'FALSE',
      date: g.date || '',
    }));
    results.vision = syncFullSheet(SHEETS.VISION, HEADERS.VISION, formatted);
  }
  
  if (data.streak) {
    results.streak = syncKeyValueData(SHEETS.STREAK, data.streak);
  }
  
  if (data.liked) {
    results.liked = syncListData(SHEETS.LIKED, data.liked);
  }
  
  return results;
}

// ── Test function — run this manually to verify setup ──
function testSetup() {
  initSheets();
  Logger.log('✅ All sheets created successfully!');
  Logger.log('Sheet ID: ' + SHEET_ID);
  Logger.log('Sheets: ' + SpreadsheetApp.getActiveSpreadsheet().getSheets().map(s => s.getName()).join(', '));
}
