import 'dotenv/config';
import { google } from 'googleapis';
import path from 'path';
import fs from 'fs';

const SPREADSHEET_ID = process.env.SPREADSHEET_ID;
const DRIVE_PARENT_FOLDER_ID = process.env.DRIVE_PARENT_FOLDER_ID;
const SHEET_NAME_ENV = process.env.SHEET_NAME || '';

if (!SPREADSHEET_ID) throw new Error('Missing SPREADSHEET_ID in .env');
if (!DRIVE_PARENT_FOLDER_ID) throw new Error('Missing DRIVE_PARENT_FOLDER_ID in .env');

function requireCredsFile() {
  const p = process.env.GOOGLE_APPLICATION_CREDENTIALS || '';
  if (!p) throw new Error('Missing GOOGLE_APPLICATION_CREDENTIALS in .env');
  if (!fs.existsSync(p)) throw new Error(`Credentials file not found: ${p}`);
  return p;
}

function generateAppId(prefix = 'SSM-FB-2569') {
  const d = new Date();
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  const rand = String(Math.floor(Math.random() * 9000) + 1000);
  return `${prefix}-${y}${m}${day}-${rand}`;
}

async function getAuth() {
  requireCredsFile();
  const auth = new google.auth.GoogleAuth({
    scopes: [
      'https://www.googleapis.com/auth/spreadsheets',
      'https://www.googleapis.com/auth/drive'
    ]
  });
  return auth;
}

async function getFirstSheetTitle(sheetsApi) {
  const meta = await sheetsApi.spreadsheets.get({ spreadsheetId: SPREADSHEET_ID });
  const sheets = meta.data.sheets || [];
  if (sheets.length === 0) throw new Error('No sheets found in spreadsheet.');
  return sheets[0].properties?.title;
}

function indexByHeader(headers) {
  const map = new Map();
  headers.forEach((h, i) => map.set(String(h).trim(), i));
  return map;
}

async function ensureDriveFolder(driveApi, parentId, folderName) {
  // Find existing folder by name under parent
  const q = [
    `'${parentId}' in parents`,
    `name='${folderName.replace(/'/g, "\\'")}'`,
    "mimeType='application/vnd.google-apps.folder'",
    "trashed=false"
  ].join(' and ');

  const res = await driveApi.files.list({
    q,
    fields: 'files(id, name, webViewLink)',
    supportsAllDrives: true,
    includeItemsFromAllDrives: true
  });

  if (res.data.files && res.data.files.length > 0) {
    return res.data.files[0]; // {id,name,webViewLink}
  }

  // Create folder
  const created = await driveApi.files.create({
    requestBody: {
      name: folderName,
      mimeType: 'application/vnd.google-apps.folder',
      parents: [parentId]
    },
    fields: 'id, name, webViewLink',
    supportsAllDrives: true
  });

  return created.data;
}

async function main() {
  const auth = await getAuth();
  const sheetsApi = google.sheets({ version: 'v4', auth });
  const driveApi = google.drive({ version: 'v3', auth });

  const sheetName = SHEET_NAME_ENV || await getFirstSheetTitle(sheetsApi);

  // Read all values (including header row)
  const range = `${sheetName}!A:ZZ`;
  const read = await sheetsApi.spreadsheets.values.get({
    spreadsheetId: SPREADSHEET_ID,
    range
  });

  const values = read.data.values || [];
  if (values.length < 2) {
    console.log('No data rows yet.');
    return;
  }

  const headers = values[0];
  const headerMap = indexByHeader(headers);

  // Ensure output columns exist
  const outCols = ['เลขใบสมัคร', 'โฟลเดอร์เอกสาร'];
  let needsHeaderUpdate = false;
  for (const c of outCols) {
    if (!headerMap.has(c)) {
      headers.push(c);
      needsHeaderUpdate = true;
    }
  }

  // If headers changed, write back header row
  if (needsHeaderUpdate) {
    await sheetsApi.spreadsheets.values.update({
      spreadsheetId: SPREADSHEET_ID,
      range: `${sheetName}!A1`,
      valueInputOption: 'RAW',
      requestBody: { values: [headers] }
    });
    // rebuild map after update
    headerMap.clear?.();
  }

  // Re-fetch headers map safely
  const headerMap2 = indexByHeader(headers);

  const colAppId = headerMap2.get('เลขใบสมัคร');
  const colFolder = headerMap2.get('โฟลเดอร์เอกสาร');

  // Optional: use name fields if exist
  const colPrefix = headerMap2.get('คำนำหน้า');
  const colFirst = headerMap2.get('ชื่อ');
  const colLast = headerMap2.get('นามสกุล');

  const updates = [];

  // Loop rows (start from row 2)
  for (let r = 1; r < values.length; r++) {
    const row = values[r];

    const existingAppId = row[colAppId] || '';
    const existingFolderUrl = row[colFolder] || '';

    if (existingAppId && existingFolderUrl) continue; // already processed

    const prefix = colPrefix != null ? (row[colPrefix] || '') : '';
    const first = colFirst != null ? (row[colFirst] || '') : '';
    const last = colLast != null ? (row[colLast] || '') : '';
    const fullName = `${prefix ? prefix + ' ' : ''}${first} ${last}`.trim();

    const appId = existingAppId || generateAppId('SSM-FB-2569');

    // folder name could include name (optional) but safest is just appId
    const folderName = appId;

    const folder = await ensureDriveFolder(driveApi, DRIVE_PARENT_FOLDER_ID, folderName);
    const folderUrl = folder.webViewLink || `https://drive.google.com/drive/folders/${folder.id}`;

    // Prepare row update: A row update must specify exact range cells
    // Find A1 notation for the cells we will update (by column index)
    const rowNumber = r + 1;

    updates.push({
      range: `${sheetName}!${colToA1_(colAppId)}${rowNumber}`,
      values: [[appId]]
    });
    updates.push({
      range: `${sheetName}!${colToA1_(colFolder)}${rowNumber}`,
      values: [[folderUrl]]
    });

    console.log(`Processed row ${rowNumber}: ${fullName || '(no name)'} -> ${appId}`);
  }

  // Batch update
  if (updates.length > 0) {
    await sheetsApi.spreadsheets.values.batchUpdate({
      spreadsheetId: SPREADSHEET_ID,
      requestBody: {
        valueInputOption: 'RAW',
        data: updates
      }
    });
    console.log(`✅ Updated ${updates.length} cells.`);
  } else {
    console.log('✅ Nothing to update. All rows already processed.');
  }
}

// Convert 0-based column index to A1 column letters
function colToA1_(colIdx) {
  let n = colIdx + 1;
  let s = '';
  while (n > 0) {
    const mod = (n - 1) % 26;
    s = String.fromCharCode(65 + mod) + s;
    n = Math.floor((n - mod) / 26);
  }
  return s;
}

main().catch((e) => {
  console.error('❌ Error:', e.message);
  process.exit(1);
});
