const express = require('express');
const bcrypt = require('bcryptjs');
const session = require('express-session');
const path = require('path');
const fs = require('fs');
const XLSX = require('xlsx');
const { google } = require('googleapis');

const app = express();
app.set('trust proxy', 1);
const PORT = process.env.PORT || 3000;

const SPREADSHEET_ID =
  process.env.GOOGLE_SHEET_ID || '1f_oGkCDSCogGcl1JkyR4N7Beczs6KIm1Mgrnan_w548';

const GWMR_CSV_PATH = path.join(__dirname, 'GWMR Meta Data.csv');
const PIB_NHP_XLSX_PATH = path.join(__dirname, 'NHP-PIB Meta data.xlsx');

app.use(express.json());
app.use(express.urlencoded({ extended: true }));
app.use(
  session({
    secret: process.env.SESSION_SECRET || 'cgwb_local_secret_key_2026',
    resave: false,
    saveUninitialized: false
  })
);

app.get('/pwabuilder-sw.js', (req, res) => {
  res.setHeader('Cache-Control', 'no-cache, no-store, must-revalidate');
  res.setHeader('Service-Worker-Allowed', '/');
  res.sendFile(path.join(__dirname, 'public', 'pwabuilder-sw.js'));
});

app.use(express.static(path.join(__dirname, 'public')));

let gwmrMetaWells = [];
let pibMetaWells = [];
let nhpMetaWells = [];

function mapRowToWell(r, projectName) {
  const cleanRow = {};
  Object.keys(r).forEach((k) => {
    cleanRow[k.trim().toLowerCase()] = String(r[k] ?? '').trim();
  });

  const getVal = (keys) => {
    for (const k of keys) {
      if (cleanRow[k] !== undefined && cleanRow[k] !== '') return cleanRow[k];
    }
    return '';
  };

  return {
    project_name: projectName,
    well_id: getVal(['wellno', 'well id', 'well_id', 'wellid', 'site id', 'id']),
    dwlr_id: getVal(['dwlr_id', 'dwlrid']),
    well_type: getVal(['well_type', 'well type', 'welltype', 'type']),
    district: getVal(['district', 'dist']),
    taluka: getVal(['block_taluk', 'taluka', 'taluk', 'block', 'subdistrict']),
    village: getVal(['village', 'vill']),
    longitude: getVal(['easting', 'longitude', 'long', 'lon']),
    latitude: getVal(['northing', 'latitude', 'lat'])
  };
}

function loadGwmrCsvMemory() {
  if (!fs.existsSync(GWMR_CSV_PATH)) {
    gwmrMetaWells = [];
    return;
  }
  try {
    const workbook = XLSX.readFile(GWMR_CSV_PATH);
    const sheetName = workbook.SheetNames[0];
    const rows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { defval: '' });
    gwmrMetaWells = rows
      .map((r) => mapRowToWell(r, 'GWMR'))
      .filter((w) => w.well_id && w.latitude && w.longitude);
  } catch (err) {
    console.log('Error reading GWMR CSV:', err.message);
  }
}

function loadPibNhpExcelMemory() {
  if (!fs.existsSync(PIB_NHP_XLSX_PATH)) {
    pibMetaWells = [];
    nhpMetaWells = [];
    return;
  }
  try {
    const workbook = XLSX.readFile(PIB_NHP_XLSX_PATH);
    if (workbook.SheetNames.includes('PIB')) {
      const pibRows = XLSX.utils.sheet_to_json(workbook.Sheets['PIB'], { defval: '' });
      pibMetaWells = pibRows
        .map((r) => mapRowToWell(r, 'PIB'))
        .filter((w) => w.well_id);
    }
    if (workbook.SheetNames.includes('NHP')) {
      const nhpRows = XLSX.utils.sheet_to_json(workbook.Sheets['NHP'], { defval: '' });
      nhpMetaWells = nhpRows
        .map((r) => mapRowToWell(r, 'NHP'))
        .filter((w) => w.well_id);
    }
  } catch (err) {
    console.log('Error reading NHP-PIB Meta data.xlsx:', err.message);
  }
}

function reloadAllMetaMemory() {
  loadGwmrCsvMemory();
  loadPibNhpExcelMemory();
}

reloadAllMetaMemory();

// ---------------- DMS WELL ID GENERATOR ----------------
function toDmsPart(val, degDigits) {
  const abs = Math.abs(Number(val));
  const deg = Math.floor(abs);
  const remMin = (abs - deg) * 60;
  const min = Math.floor(remMin);
  const sec = Math.round((remMin - min) * 60);
  const dStr = String(deg).padStart(degDigits, '0');
  const mStr = String(min).padStart(2, '0');
  const sStr = String(sec % 60).padStart(2, '0');
  return `${dStr}${mStr}${sStr}`;
}

function generateDmsWellId(lat, lon, existingSet) {
  const latNum = Number(lat);
  const lonNum = Number(lon);
  if (Number.isNaN(latNum) || Number.isNaN(lonNum)) return '';
  const prefix = `W${toDmsPart(latNum, 2)}${toDmsPart(lonNum, 3)}`;
  for (let i = 1; i <= 99; i++) {
    const candidate = `${prefix}${String(i).padStart(2, '0')}`;
    if (!existingSet.has(candidate.toLowerCase())) return candidate;
  }
  return `${prefix}${Date.now().toString().slice(-2)}`;
}

// ---------------- META FILE APPEND (LAST ROW, HEADERS UNTOUCHED) ----------------
function appendWellToMetaFiles(well) {
  const proj = String(well.project_name || '').trim().toUpperCase();

  if (proj === 'GWMR' && fs.existsSync(GWMR_CSV_PATH)) {
    const wb = XLSX.readFile(GWMR_CSV_PATH);
    const sheetName = wb.SheetNames[0];
    const ws = wb.Sheets[sheetName];
    const headers = XLSX.utils.sheet_to_json(ws, { header: 1 })[0] || [
      'Well ID ',
      'Well_Type',
      'district',
      'Block_Taluk',
      'village',
      'Easting',
      'Northing'
    ];
    const rowObj = {};
    headers.forEach((h) => {
      const key = String(h || '').trim().toLowerCase();
      if (key === 'well id') rowObj[h] = well.well_id;
      else if (key === 'well_type') rowObj[h] = well.well_type;
      else if (key === 'district') rowObj[h] = well.district;
      else if (key === 'block_taluk') rowObj[h] = well.taluka;
      else if (key === 'village') rowObj[h] = well.village;
      else if (key === 'easting') rowObj[h] = well.longitude;
      else if (key === 'northing') rowObj[h] = well.latitude;
      else rowObj[h] = '';
    });
    XLSX.utils.sheet_add_json(ws, [rowObj], { origin: -1, skipHeader: true });
    XLSX.writeFile(wb, GWMR_CSV_PATH);
  }

  if ((proj === 'PIB' || proj === 'NHP') && fs.existsSync(PIB_NHP_XLSX_PATH)) {
    const wb = XLSX.readFile(PIB_NHP_XLSX_PATH);
    const targetSheet = wb.Sheets[proj];
    if (targetSheet) {
      const headers = XLSX.utils.sheet_to_json(targetSheet, { header: 1 })[0] || [];
      const rowObj = {};
      headers.forEach((h) => {
        const key = String(h || '').trim().toLowerCase();
        if (key === 'wellno') rowObj[h] = well.well_id;
        else if (key === 'dwlr_id') rowObj[h] = well.dwlr_id || '';
        else if (key === 'district') rowObj[h] = well.district;
        else if (key === 'block_taluk') rowObj[h] = well.taluka;
        else if (key === 'village') rowObj[h] = well.village;
        else if (key === 'easting') rowObj[h] = well.longitude;
        else if (key === 'northing') rowObj[h] = well.latitude;
        else if (key === 'well_type') rowObj[h] = well.well_type;
        else if (key === 'project') rowObj[h] = proj;
        else rowObj[h] = '';
      });
      XLSX.utils.sheet_add_json(targetSheet, [rowObj], { origin: -1, skipHeader: true });
      XLSX.writeFile(wb, PIB_NHP_XLSX_PATH);
    }
  }

  reloadAllMetaMemory();
}

// ---------------- GOOGLE SHEETS DATABASE HELPER ----------------
const SHEET_HEADERS = {
  Users: [
    'id', 'username', 'password', 'plain_password', 'role',
    'full_name', 'designation', 'email', 'mobile', 'assigned_project'
  ],
  Wells: [
    'id', 'project_name', 'well_id', 'district', 'taluka', 'village',
    'well_type', 'latitude', 'longitude', 'created_by', 'created_at'
  ],
  Records: [
    'id', 'project_name', 'submitted_by', 'season', 'district', 'taluka',
    'village', 'well_type', 'well_id', 'water_level', 'ec', 'temperature',
    'latitude', 'longitude', 'entry_datetime', 'remarks', 'created_at'
  ]
};

let sheetsClientPromise = null;

function getServiceAccountCredentials() {
  if (process.env.GOOGLE_SERVICE_ACCOUNT_JSON) {
    return JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON);
  }
  if (process.env.GOOGLE_CLIENT_EMAIL && process.env.GOOGLE_PRIVATE_KEY) {
    return {
      client_email: process.env.GOOGLE_CLIENT_EMAIL,
      private_key: process.env.GOOGLE_PRIVATE_KEY.replace(/\\n/g, '\n')
    };
  }
  const localKeyPath = path.join(__dirname, 'service-account.json');
  if (fs.existsSync(localKeyPath)) {
    return JSON.parse(fs.readFileSync(localKeyPath, 'utf8'));
  }
  throw new Error('Missing Google Service Account credentials.');
}

async function getSheetsClient() {
  if (!sheetsClientPromise) {
    sheetsClientPromise = (async () => {
      const credentials = getServiceAccountCredentials();
      const auth = new google.auth.GoogleAuth({
        credentials,
        scopes: ['https://www.googleapis.com/auth/spreadsheets']
      });
      return google.sheets({ version: 'v4', auth });
    })();
  }
  return sheetsClientPromise;
}

async function ensureSheetTabAndHeaders(tabName) {
  const sheets = await getSheetsClient();
  const expectedHeaders = SHEET_HEADERS[tabName] || [];
  const meta = await sheets.spreadsheets.get({ spreadsheetId: SPREADSHEET_ID });
  const existingTitles = (meta.data.sheets || []).map((s) => s.properties.title);
  if (!existingTitles.includes(tabName)) {
    await sheets.spreadsheets.batchUpdate({
      spreadsheetId: SPREADSHEET_ID,
      requestBody: { requests: [{ addSheet: { properties: { title: tabName } } }] }
    });
  }
  const readRes = await sheets.spreadsheets.values.get({
    spreadsheetId: SPREADSHEET_ID,
    range: `${tabName}!A1:Z1`
  });
  const firstRow = (readRes.data.values && readRes.data.values[0]) || [];
  if (firstRow.length === 0 && expectedHeaders.length > 0) {
    await sheets.spreadsheets.values.update({
      spreadsheetId: SPREADSHEET_ID,
      range: `${tabName}!A1`,
      valueInputOption: 'USER_ENTERED',
      requestBody: { values: [expectedHeaders] }
    });
  }
}

async function readSheetObjects(tabName) {
  await ensureSheetTabAndHeaders(tabName);
  const sheets = await getSheetsClient();
  const res = await sheets.spreadsheets.values.get({
    spreadsheetId: SPREADSHEET_ID,
    range: `${tabName}!A1:Z5000`
  });
  const rows = res.data.values || [];
  if (rows.length <= 1) return [];
  const headers = rows[0].map((h) => String(h || '').trim());
  return rows
    .slice(1)
    .filter((r) => r.some((cell) => String(cell ?? '').trim() !== ''))
    .map((r, idx) => {
      const obj = { _rowNumber: idx + 2 };
      headers.forEach((h, cIdx) => {
        if (h) obj[h] = r[cIdx] !== undefined ? String(r[cIdx]) : '';
      });
      if (obj.id !== undefined && obj.id !== '' && !Number.isNaN(Number(obj.id))) {
        obj.id = Number(obj.id);
      }
      return obj;
    });
}

async function appendSheetRow(tabName, rowObject) {
  await ensureSheetTabAndHeaders(tabName);
  const sheets = await getSheetsClient();
  const res = await sheets.spreadsheets.values.get({
    spreadsheetId: SPREADSHEET_ID,
    range: `${tabName}!A1:Z1`
  });
  const headers = ((res.data.values && res.data.values[0]) || SHEET_HEADERS[tabName] || []).map((h) =>
    String(h || '').trim()
  );
  const valuesRow = headers.map((h) => (rowObject[h] !== undefined ? String(rowObject[h]) : ''));
  await sheets.spreadsheets.values.append({
    spreadsheetId: SPREADSHEET_ID,
    range: `${tabName}!A:Z`,
    valueInputOption: 'USER_ENTERED',
    requestBody: { values: [valuesRow] }
  });
}

function getNextId(items) {
  let maxId = 0;
  for (const item of items || []) {
    const num = Number(item.id);
    if (!Number.isNaN(num) && num > maxId) maxId = num;
  }
  return maxId + 1;
}

function checkAuth(role) {
  return (req, res, next) => {
    if (!req.session.user) return res.redirect('/');
    if (role && req.session.user.role !== role) return res.status(403).send('Access Denied');
    next();
  };
}

function checkLoggedIn(req, res, next) {
  if (!req.session.user) return res.status(401).json({ success: false, message: 'Not logged in.' });
  next();
}

const VALID_PROJECTS = ['PIB', 'NHP', 'GWMR', 'NAQUIM'];

async function getAllExistingWellIdsSet() {
  const set = new Set();
  [...gwmrMetaWells, ...pibMetaWells, ...nhpMetaWells].forEach((w) => {
    if (w.well_id) set.add(String(w.well_id).trim().toLowerCase());
  });
  try {
    const sheetWells = await readSheetObjects('Wells');
    sheetWells.forEach((w) => {
      if (w.well_id) set.add(String(w.well_id).trim().toLowerCase());
    });
  } catch (_) {}
  return set;
}

app.post('/api/create-well', checkLoggedIn, async (req, res) => {
  try {
    const { project_name, well_id, district, taluka, village, well_type, latitude, longitude } =
      req.body;

    if (!project_name || !district || !taluka || !village || !latitude || !longitude) {
      return res.json({
        success: false,
        message: 'Please fill Project, District, Taluka, Village, Latitude, and Longitude.'
      });
    }

    const cleanProj = String(project_name).trim().toUpperCase();
    if (!VALID_PROJECTS.includes(cleanProj)) {
      return res.json({ success: false, message: 'Invalid project selected.' });
    }

    const existingSet = await getAllExistingWellIdsSet();
    let finalWellId = String(well_id || '').trim();
    if (!finalWellId) {
      finalWellId = generateDmsWellId(latitude, longitude, existingSet);
    }

    if (!/^W\d{14,}$/i.test(finalWellId)) {
      return res.json({
        success: false,
        message: 'Well ID must start with W and follow DMS format (e.g., W195414077345601).'
      });
    }

    if (existingSet.has(finalWellId.toLowerCase())) {
      return res.json({
        success: false,
        message: `Duplicate Well ID Blocked! "${finalWellId}" already exists.`
      });
    }

    const sheetWells = await readSheetObjects('Wells');
    const cleanWell = {
      id: getNextId(sheetWells),
      project_name: cleanProj,
      well_id: finalWellId,
      district: String(district).trim(),
      taluka: String(taluka).trim(),
      village: String(village).trim(),
      well_type: String(well_type || 'Bore Well').trim(),
      latitude: String(latitude).trim(),
      longitude: String(longitude).trim(),
      created_by: req.session.user.username,
      created_at: new Date().toISOString()
    };

    await appendSheetRow('Wells', cleanWell);
    appendWellToMetaFiles(cleanWell);

    res.json({
      success: true,
      well: cleanWell,
      message: `Unique Well ID "${cleanWell.well_id}" created and added to ${cleanProj} meta sheet!`
    });
  } catch (err) {
    res.json({ success: false, message: 'Error saving new Well ID: ' + err.message });
  }
});

app.get('/api/well-counts', checkAuth('admin'), async (req, res) => {
  reloadAllMetaMemory();
  let naquimCount = 0;
  try {
    const sheetWells = await readSheetObjects('Wells');
    naquimCount = sheetWells.filter(
      (w) => String(w.project_name || '').trim().toUpperCase() === 'NAQUIM'
    ).length;
  } catch (_) {}

  const counts = {
    PIB: pibMetaWells.length,
    NHP: nhpMetaWells.length,
    GWMR: gwmrMetaWells.length,
    NAQUIM: naquimCount
  };
  counts.TOTAL = counts.PIB + counts.NHP + counts.GWMR + counts.NAQUIM;
  res.json(counts);
});

app.listen(PORT, async () => {
  console.log(`CGWB App running at: http://localhost:${PORT}`);
});
