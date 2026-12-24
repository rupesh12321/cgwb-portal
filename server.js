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

const META_TABS = {
  PIB: 'PIB_Meta',
  NHP: 'NHP_Meta',
  GWMR: 'GWMR_Meta',
  NAQUIM: 'NAQUIM_Meta'
};

const VALID_PROJECTS = ['PIB', 'NHP', 'GWMR', 'NAQUIM'];

// 15 Ground Water Monitoring Routes -> Normalized District Aliases
const GWMR_ROUTE_DISTRICTS = {
  'Route 1 - Pune & Raigad': ['pune', 'raigad'],
  'Route 2 - Thane, Palghar & Mumbai': ['thane', 'palghar', 'mumbai', 'mumbai suburban', 'mumbai city'],
  'Route 3 - Ahilyanagar & Beed': ['ahilyanagar', 'ahmednagar', 'beed'],
  'Route 4 - Kolhapur, Satara & Sangli': ['kolhapur', 'satara', 'sangli'],
  'Route 5 - Parbhani, Hingoli & Nanded': ['parbhani', 'hingoli', 'nanded'],
  'Route 6 - Akola, Washim & Buldhana': ['akola', 'washim', 'buldhana'],
  'Route 7 - Nashik, Dhule & Nandurbar': ['nashik', 'dhule', 'nandurbar'],
  'Route 8 - Chandrapur & Gadchiroli': ['chandrapur', 'gadchiroli'],
  'Route 9 - Chhatrapati Sambhajinagar, Jalgaon & Jalna': ['chhatrapati sambhajinagar', 'aurangabad', 'jalgaon', 'jalna'],
  'Route 10 - Ratnagiri & Sindhudurg': ['ratnagiri', 'sindhudurg'],
  'Route 11 - Wardha & Yavatmal': ['wardha', 'yavatmal'],
  'Route 12 - Dharashiv, Latur & Solapur': ['dharashiv', 'osmanabad', 'latur', 'solapur'],
  'Route 13 - Amravati': ['amravati'],
  'Route 14 - Bhandara & Gondia': ['bhandara', 'gondia'],
  'Route 15 - Nagpur Urban & Rural': ['nagpur', 'nagpur urban', 'nagpur rural']
};

function normalizeDistrictName(val) {
  return String(val ?? '')
    .toLowerCase()
    .replace(/district/gi, '')
    .replace(/[^a-z0-9\s]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function resolveRouteKey(routeVal) {
  const raw = String(routeVal ?? '').trim();
  if (!raw || raw.toUpperCase() === 'ALL') return '';
  if (GWMR_ROUTE_DISTRICTS[raw]) return raw;
  const rawLower = raw.toLowerCase();
  const matched = Object.keys(GWMR_ROUTE_DISTRICTS).find((k) => {
    const kLower = k.toLowerCase();
    if (kLower === rawLower) return true;
    const m = rawLower.match(/^route\s*\d+/);
    return m && kLower.startsWith(m[0]);
  });
  return matched || raw;
}

function filterWellsByRoute(wells, project, routeVal) {
  if (String(project || '').trim().toUpperCase() !== 'GWMR') return wells;
  const key = resolveRouteKey(routeVal);
  if (!key || !GWMR_ROUTE_DISTRICTS[key]) return wells;
  const allowed = GWMR_ROUTE_DISTRICTS[key];
  return (wells || []).filter((w) => {
    const norm = normalizeDistrictName(w?.district);
    return allowed.some((d) => norm === d || norm.includes(d));
  });
}

function colIndexToLetter(index) {
  let num = index + 1;
  let letters = '';
  while (num > 0) {
    const rem = (num - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    num = Math.floor((num - 1) / 26);
  }
  return letters;
}

app.use(express.json());
app.use(express.urlencoded({ extended: true }));
app.use(
  session({
    secret: process.env.SESSION_SECRET || 'cgwb_local_secret_key_2026',
    resave: false,
    saveUninitialized: false
  })
);

// Ensure Service Worker updates immediately on mobile/PWA
app.get('/pwabuilder-sw.js', (req, res) => {
  res.setHeader('Cache-Control', 'no-cache, no-store, must-revalidate');
  res.setHeader('Service-Worker-Allowed', '/');
  res.sendFile(path.join(__dirname, 'public', 'pwabuilder-sw.js'));
});

app.use(express.static(path.join(__dirname, 'public')));

// ---------------- GOOGLE SHEETS DATABASE HELPER ----------------
const SHEET_HEADERS = {
  Users: [
    'id', 'username', 'password', 'plain_password', 'role',
    'full_name', 'designation', 'email', 'mobile', 'assigned_project', 'assigned_routes'
  ],
  Wells: [
    'id', 'project_name', 'well_id', 'district', 'taluka', 'village',
    'well_type', 'latitude', 'longitude', 'created_by', 'created_at'
  ],
  Records: [
    'id', 'project_name', 'submitted_by', 'season', 'district', 'taluka',
    'village', 'well_type', 'well_id', 'water_level', 'ec', 'temperature',
    'latitude', 'longitude', 'entry_datetime', 'remarks', 'created_at'
  ],
  PIB_Meta: [
    'WellNo', 'DWLR_ID', 'District', 'Block_Taluk', 'Village', 'Basin',
    'Sub_basin', 'Geology', 'Easting', 'Northing', 'Well_Type', 'Well_subtype',
    'Well_Depth', 'Aquifer Tapped', 'Well_use', 'MP', 'RL', 'Category', 'Project'
  ],
  NHP_Meta: [
    'WellNo', 'DWLR_ID', 'District', 'Block_Taluk', 'Village', 'Basin',
    'Sub_basin', 'Geology', 'Easting', 'Northing', 'Well_Type', 'Well_subtype',
    'Well_Depth', 'Aquifer Tapped', 'Well_use', 'MP', 'RL', 'Category', 'Project'
  ],
  GWMR_Meta: [
    'Well ID ', 'Well_Type', 'district', 'Block_Taluk', 'village', 'Easting', 'Northing'
  ],
  NAQUIM_Meta: [
    'WellNo', 'DWLR_ID', 'District', 'Block_Taluk', 'Village', 'Easting',
    'Northing', 'Well_Type', 'Project'
  ]
};

let sheetsClientPromise = null;
let sheetMetaCache = null;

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
  throw new Error(
    'Missing Google Service Account credentials. Set GOOGLE_SERVICE_ACCOUNT_JSON or GOOGLE_CLIENT_EMAIL + GOOGLE_PRIVATE_KEY.'
  );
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

async function getSpreadsheetTitles(forceRefresh = false) {
  const now = Date.now();
  if (!forceRefresh && sheetMetaCache && now - sheetMetaCache.ts < 5 * 60 * 1000) {
    return sheetMetaCache.titles;
  }
  const sheets = await getSheetsClient();
  const meta = await sheets.spreadsheets.get({ spreadsheetId: SPREADSHEET_ID });
  const titles = (meta.data.sheets || []).map((s) => s.properties.title);
  sheetMetaCache = { ts: now, titles };
  return titles;
}

async function ensureSheetTabAndHeaders(tabName) {
  const sheets = await getSheetsClient();
  const expectedHeaders = SHEET_HEADERS[tabName] || [];
  let existingTitles = await getSpreadsheetTitles(false);

  if (!existingTitles.includes(tabName)) {
    await sheets.spreadsheets.batchUpdate({
      spreadsheetId: SPREADSHEET_ID,
      requestBody: { requests: [{ addSheet: { properties: { title: tabName } } }] }
    });
    existingTitles = await getSpreadsheetTitles(true);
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

async function readSheetRaw(tabName) {
  await ensureSheetTabAndHeaders(tabName);
  const sheets = await getSheetsClient();
  const res = await sheets.spreadsheets.values.get({
    spreadsheetId: SPREADSHEET_ID,
    range: `${tabName}!A:Z`
  });
  const rows = res.data.values || [];
  if (rows.length === 0) return { headers: SHEET_HEADERS[tabName] || [], rows: [] };
  const headers = rows[0].map((h) => String(h || '').trim());
  const dataRows = rows
    .slice(1)
    .filter((r) => r.some((cell) => String(cell ?? '').trim() !== ''));
  return { headers, rows: dataRows };
}

async function readSheetObjects(tabName) {
  const { headers, rows } = await readSheetRaw(tabName);
  if (rows.length === 0) return [];
  return rows.map((r, idx) => {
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
  const rawHeaders = (res.data.values && res.data.values[0]) || SHEET_HEADERS[tabName] || [];
  const valuesRow = rawHeaders.map((h) => {
    const exactKey = String(h || '');
    const trimmedKey = exactKey.trim().toLowerCase();
    if (rowObject[exactKey] !== undefined) return String(rowObject[exactKey]);
    const matchKey = Object.keys(rowObject).find(
      (k) => String(k).trim().toLowerCase() === trimmedKey
    );
    return matchKey !== undefined ? String(rowObject[matchKey]) : '';
  });

  await sheets.spreadsheets.values.append({
    spreadsheetId: SPREADSHEET_ID,
    range: `${tabName}!A:Z`,
    valueInputOption: 'USER_ENTERED',
    requestBody: { values: [valuesRow] }
  });
}

async function updateSheetCell(tabName, rowNumber, columnName, newValue) {
  const sheets = await getSheetsClient();
  const headerRes = await sheets.spreadsheets.values.get({
    spreadsheetId: SPREADSHEET_ID,
    range: `${tabName}!A1:Z1`
  });
  const headers = (headerRes.data.values && headerRes.data.values[0]) || [];
  const colIndex = headers.findIndex(
    (h) => String(h || '').trim().toLowerCase() === String(columnName || '').trim().toLowerCase()
  );
  if (colIndex === -1) return false;

  const colLetter = colIndexToLetter(colIndex);
  await sheets.spreadsheets.values.update({
    spreadsheetId: SPREADSHEET_ID,
    range: `${tabName}!${colLetter}${rowNumber}`,
    valueInputOption: 'USER_ENTERED',
    requestBody: { values: [[String(newValue)]] }
  });
  return true;
}

function getNextId(items) {
  let maxId = 0;
  for (const item of items || []) {
    const num = Number(item.id);
    if (!Number.isNaN(num) && num > maxId) maxId = num;
  }
  return maxId + 1;
}

// ---------------- META DATA MEMORY CACHE (FROM GOOGLE SHEETS) ----------------
let metaCache = {
  ts: 0,
  PIB: [],
  NHP: [],
  GWMR: [],
  NAQUIM: []
};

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

async function reloadAllMetaMemory(force = false) {
  const now = Date.now();
  if (!force && metaCache.ts && now - metaCache.ts < 60 * 1000) {
    return metaCache;
  }

  const next = { ts: now, PIB: [], NHP: [], GWMR: [], NAQUIM: [] };
  for (const proj of VALID_PROJECTS) {
    const tab = META_TABS[proj];
    try {
      const rows = await readSheetObjects(tab);
      next[proj] = rows
        .map((r) => mapRowToWell(r, proj))
        .filter((w) => w.well_id);
    } catch (err) {
      console.log(`Error loading ${tab}:`, err.message);
      next[proj] = metaCache[proj] || [];
    }
  }

  metaCache = next;
  console.log(
    `Meta Cache Loaded from Google Sheets -> PIB: ${metaCache.PIB.length}, NHP: ${metaCache.NHP.length}, GWMR: ${metaCache.GWMR.length}, NAQUIM: ${metaCache.NAQUIM.length}`
  );
  return metaCache;
}

async function appendWellToMetaSheet(well) {
  const proj = String(well.project_name || '').trim().toUpperCase();
  const tab = META_TABS[proj];
  if (!tab) return;

  const rowObj = {
    WellNo: well.well_id,
    'Well ID ': well.well_id,
    DWLR_ID: well.dwlr_id || '',
    District: well.district,
    district: well.district,
    Block_Taluk: well.taluka,
    Village: well.village,
    village: well.village,
    Easting: well.longitude,
    Northing: well.latitude,
    Well_Type: well.well_type,
    Well_subtype: '',
    Well_Depth: '',
    'Aquifer Tapped': '',
    Well_use: '',
    MP: '',
    RL: '',
    Category: '',
    Project: proj
  };

  await appendSheetRow(tab, rowObj);
  await reloadAllMetaMemory(true);
}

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

async function initGoogleSheetDatabase() {
  try {
    await ensureSheetTabAndHeaders('Users');
    await ensureSheetTabAndHeaders('Wells');
    await ensureSheetTabAndHeaders('Records');

    const users = await readSheetObjects('Users');
    const adminExists = users.some(
      (u) => String(u.username || '').trim().toLowerCase() === 'admin'
    );

    if (!adminExists) {
      const adminHash = bcrypt.hashSync('admin123', 10);
      await appendSheetRow('Users', {
        id: getNextId(users),
        username: 'admin',
        password: adminHash,
        plain_password: 'admin123',
        role: 'admin',
        full_name: 'Main Administrator',
        designation: 'Admin - CGWB',
        email: 'admin@cgwb.gov.in',
        mobile: '9999999999',
        assigned_project: 'ALL',
        assigned_routes: ''
      });
      console.log('Default admin user created in Google Sheet (Users tab).');
    }

    await reloadAllMetaMemory(true);
    console.log(`Google Sheet Database Connected (${SPREADSHEET_ID})!`);
  } catch (err) {
    console.error('Google Sheet Init Error:', err.message);
  }
}

function getDistanceInMeters(lat1, lon1, lat2, lon2) {
  const R = 6371000;
  const toRad = (deg) => (deg * Math.PI) / 180;
  const dLat = toRad(lat2 - lat1);
  const dLon = toRad(lon2 - lon1);
  const a =
    Math.sin(dLat / 2) * Math.sin(dLat / 2) +
    Math.cos(toRad(lat1)) *
      Math.cos(toRad(lat2)) *
      Math.sin(dLon / 2) *
      Math.sin(dLon / 2);
  const c = 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
  return R * c;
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

// ---------------- AUTH & PAGE ROUTES ----------------
app.get('/', (req, res) => {
  if (req.session.user) {
    return res.redirect(req.session.user.role === 'admin' ? '/admin' : '/user');
  }
  res.sendFile(path.join(__dirname, 'public', 'login.html'));
});

app.post('/login', async (req, res) => {
  try {
    const { username, password } = req.body;
    const users = await readSheetObjects('Users');
    const targetUser = String(username || '').trim().toLowerCase();
    const user = users.find((u) => String(u.username || '').trim().toLowerCase() === targetUser);

    if (!user || !user.password || !bcrypt.compareSync(String(password || ''), String(user.password))) {
      return res.json({ success: false, message: 'Invalid Username or Password!' });
    }

    const assignedProject = (user.assigned_project || 'ALL').trim();
    const assignedRoutes = assignedProject.toUpperCase() === 'GWMR'
      ? resolveRouteKey(user.assigned_routes || '')
      : '';

    req.session.user = {
      id: user.id,
      username: user.username,
      role: user.role,
      full_name: user.full_name,
      designation: user.designation,
      email: user.email,
      mobile: user.mobile,
      assigned_project: assignedProject,
      assigned_routes: assignedRoutes
    };
    res.json({ success: true, role: user.role, user: req.session.user });
  } catch (err) {
    res.json({ success: false, message: 'Database error: ' + err.message });
  }
});

app.get('/logout', (req, res) => {
  req.session.destroy(() => {
    res.redirect('/');
  });
});

app.get('/admin', checkAuth('admin'), (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'admin.html'));
});

app.get('/user', checkAuth('user'), (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'user.html'));
});

app.get('/api/me', async (req, res) => {
  if (!req.session.user) return res.status(401).json({ error: 'Not logged in' });
  try {
    const users = await readSheetObjects('Users');
    const freshUser = users.find((u) => String(u.id) === String(req.session.user.id));
    if (freshUser) {
      const assignedProject = (freshUser.assigned_project || 'ALL').trim();
      const assignedRoutes = assignedProject.toUpperCase() === 'GWMR'
        ? resolveRouteKey(freshUser.assigned_routes || '')
        : '';
      req.session.user.assigned_project = assignedProject;
      req.session.user.assigned_routes = assignedRoutes;
      return res.json({
        id: freshUser.id,
        username: freshUser.username,
        role: freshUser.role,
        full_name: freshUser.full_name,
        designation: freshUser.designation,
        email: freshUser.email,
        mobile: freshUser.mobile,
        assigned_project: assignedProject,
        assigned_routes: assignedRoutes
      });
    }
    res.json(req.session.user);
  } catch (err) {
    res.json(req.session.user);
  }
});

// ---------------- USER MANAGEMENT ROUTES ----------------
app.post('/api/create-user', checkAuth('admin'), async (req, res) => {
  try {
    const { username, password, full_name, designation, email, mobile, assigned_project, assigned_routes } = req.body;
    const cleanUsername = String(username || '').trim();
    if (!cleanUsername || !password || !full_name) {
      return res.json({ success: false, message: 'Username, Password and Full Name are required.' });
    }

    const users = await readSheetObjects('Users');
    const exists = users.some(
      (u) => String(u.username || '').trim().toLowerCase() === cleanUsername.toLowerCase()
    );
    if (exists) {
      return res.json({ success: false, message: 'Username already exists!' });
    }

    const cleanProject = String(assigned_project || 'ALL').trim();
    const cleanRoute = cleanProject.toUpperCase() === 'GWMR'
      ? resolveRouteKey(assigned_routes || '')
      : '';

    const hash = bcrypt.hashSync(String(password), 10);
    await appendSheetRow('Users', {
      id: getNextId(users),
      username: cleanUsername,
      password: hash,
      plain_password: String(password),
      role: 'user',
      full_name: String(full_name).trim(),
      designation: String(designation || 'Field Officer').trim(),
      email: String(email || '').trim(),
      mobile: String(mobile || '').trim(),
      assigned_project: cleanProject,
      assigned_routes: cleanRoute
    });

    res.json({
      success: true,
      message: `New User Created! Username: ${cleanUsername} | Password: ${password}${cleanRoute ? ` | Route: ${cleanRoute}` : ''}`
    });
  } catch (err) {
    res.json({ success: false, message: 'Error creating user: ' + err.message });
  }
});

app.post('/api/update-user-project', checkAuth('admin'), async (req, res) => {
  try {
    const { user_id, assigned_project, assigned_routes } = req.body;
    if (!user_id || !assigned_project) {
      return res.json({ success: false, message: 'User and project are required.' });
    }

    const users = await readSheetObjects('Users');
    const targetUser = users.find(
      (u) => String(u.id) === String(user_id) && String(u.role || '').trim() === 'user'
    );
    if (!targetUser || !targetUser._rowNumber) {
      return res.json({ success: false, message: 'Could not update user project.' });
    }

    const cleanProj = String(assigned_project).trim();
    const cleanRoute = cleanProj.toUpperCase() === 'GWMR'
      ? resolveRouteKey(assigned_routes !== undefined ? assigned_routes : (targetUser.assigned_routes || ''))
      : '';

    await updateSheetCell('Users', targetUser._rowNumber, 'assigned_project', cleanProj);
    await updateSheetCell('Users', targetUser._rowNumber, 'assigned_routes', cleanRoute);

    res.json({
      success: true,
      message: `User assigned project updated to ${cleanProj === 'GWMR' ? 'Ground Water Monitoring' : cleanProj}${cleanRoute ? ` (${cleanRoute})` : ''}!`
    });
  } catch (err) {
    res.json({ success: false, message: 'Error updating user project: ' + err.message });
  }
});

app.post('/api/update-user-route', checkAuth('admin'), async (req, res) => {
  try {
    const { user_id, assigned_routes } = req.body;
    if (!user_id) {
      return res.json({ success: false, message: 'User is required.' });
    }

    const users = await readSheetObjects('Users');
    const targetUser = users.find(
      (u) => String(u.id) === String(user_id) && String(u.role || '').trim() === 'user'
    );
    if (!targetUser || !targetUser._rowNumber) {
      return res.json({ success: false, message: 'Could not update user route.' });
    }

    const isGwmr = String(targetUser.assigned_project || '').trim().toUpperCase() === 'GWMR';
    const cleanRoute = isGwmr ? resolveRouteKey(assigned_routes || '') : '';
    await updateSheetCell('Users', targetUser._rowNumber, 'assigned_routes', cleanRoute);

    res.json({
      success: true,
      message: cleanRoute ? `Route updated to ${cleanRoute}!` : 'Route cleared.'
    });
  } catch (err) {
    res.json({ success: false, message: 'Error updating user route: ' + err.message });
  }
});

app.get('/api/users', checkAuth('admin'), async (req, res) => {
  try {
    const users = await readSheetObjects('Users');
    const fieldUsers = users
      .filter((u) => String(u.role || '').trim() === 'user')
      .map((u) => ({
        id: u.id,
        username: u.username,
        plain_password: u.plain_password,
        full_name: u.full_name,
        designation: u.designation,
        email: u.email,
        mobile: u.mobile,
        role: u.role,
        assigned_project: u.assigned_project,
        assigned_routes: String(u.assigned_project || '').trim().toUpperCase() === 'GWMR'
          ? resolveRouteKey(u.assigned_routes || '')
          : ''
      }))
      .sort((a, b) => Number(b.id || 0) - Number(a.id || 0));
    res.json(fieldUsers);
  } catch (err) {
    res.json([]);
  }
});

// ---------------- WELLS & META ROUTES ----------------
async function getAllExistingWellIdsSet() {
  const cache = await reloadAllMetaMemory(false);
  const set = new Set();
  [...cache.PIB, ...cache.NHP, ...cache.GWMR, ...cache.NAQUIM].forEach((w) => {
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

    if (req.session.user.role !== 'admin') {
      const users = await readSheetObjects('Users');
      const uRow = users.find((u) => String(u.id) === String(req.session.user.id));
      const assignedProj = (
        (uRow && uRow.assigned_project) ||
        req.session.user.assigned_project ||
        'ALL'
      )
        .trim()
        .toUpperCase();

      if (assignedProj !== 'ALL' && cleanProj !== assignedProj) {
        const label = assignedProj === 'GWMR' ? 'Ground Water Monitoring' : assignedProj;
        return res.json({
          success: false,
          message: `Access Denied! You can only create Well IDs in your assigned project (${label}).`
        });
      }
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
    await appendWellToMetaSheet(cleanWell);

    const projDisplay = cleanProj === 'GWMR' ? 'Ground Water Monitoring' : cleanProj;
    res.json({
      success: true,
      well: cleanWell,
      message: `Unique Well ID "${cleanWell.well_id}" created and added to ${META_TABS[cleanProj]} (${projDisplay})!`
    });
  } catch (err) {
    res.json({ success: false, message: 'Error saving new Well ID: ' + err.message });
  }
});

app.get('/api/well-counts', checkAuth('admin'), async (req, res) => {
  try {
    const cache = await reloadAllMetaMemory(req.query.refresh === '1');
    const counts = {
      PIB: cache.PIB.length,
      NHP: cache.NHP.length,
      GWMR: cache.GWMR.length,
      NAQUIM: cache.NAQUIM.length
    };
    counts.TOTAL = counts.PIB + counts.NHP + counts.GWMR + counts.NAQUIM;
    res.json(counts);
  } catch (err) {
    res.json({ PIB: 0, NHP: 0, GWMR: 0, NAQUIM: 0, TOTAL: 0 });
  }
});

app.get('/api/wells', async (req, res) => {
  const project = req.query.project ? String(req.query.project).trim().toUpperCase() : '';
  try {
    const cache = await reloadAllMetaMemory(req.query.refresh === '1');
    const sheetWells = await readSheetObjects('Wells');
    const customWells = (project
      ? sheetWells.filter((w) => String(w.project_name || '').trim().toUpperCase() === project)
      : sheetWells
    ).sort((a, b) => Number(b.id || 0) - Number(a.id || 0));

    const metaList = project
      ? cache[project] || []
      : [...cache.GWMR, ...cache.PIB, ...cache.NHP, ...cache.NAQUIM];

    const seenIds = new Set(customWells.map((w) => String(w.well_id || '').trim().toLowerCase()));
    const dedupedMeta = metaList.filter((w) => {
      const k = String(w.well_id || '').trim().toLowerCase();
      if (!k || seenIds.has(k)) return false;
      seenIds.add(k);
      return true;
    });

    let combined = [...customWells, ...dedupedMeta];

    // Server-side route filtering for GWMR non-admin users
    if (project === 'GWMR' && req.session.user && req.session.user.role !== 'admin') {
      let userRoute = req.session.user.assigned_routes || '';
      try {
        const users = await readSheetObjects('Users');
        const fresh = users.find((u) => String(u.id) === String(req.session.user.id));
        if (fresh) userRoute = fresh.assigned_routes || '';
      } catch (_) {}
      combined = filterWellsByRoute(combined, 'GWMR', userRoute);
    }

    res.json(combined);
  } catch (err) {
    res.json([]);
  }
});

// ---------------- PROJECT-WISE META EXPORT (ADMIN) ----------------
app.get('/api/export-meta', checkAuth('admin'), async (req, res) => {
  try {
    const proj = String(req.query.project || 'ALL').trim().toUpperCase();
    const format = String(req.query.format || 'xlsx').trim().toLowerCase() === 'csv' ? 'csv' : 'xlsx';
    const targets = proj === 'ALL' ? VALID_PROJECTS : [proj];

    if (targets.some((p) => !VALID_PROJECTS.includes(p))) {
      return res.status(400).send('Invalid project.');
    }

    const workbook = XLSX.utils.book_new();
    let firstCsv = '';

    for (const p of targets) {
      const tab = META_TABS[p];
      const { headers, rows } = await readSheetRaw(tab);
      const aoa = [headers, ...rows];
      const ws = XLSX.utils.aoa_to_sheet(aoa);
      XLSX.utils.book_append_sheet(workbook, ws, tab);
      if (!firstCsv) {
        firstCsv = XLSX.utils.sheet_to_csv(ws);
      }
    }

    if (format === 'csv' && targets.length === 1) {
      const fileName = `CGWB_${META_TABS[targets[0]]}.csv`;
      res.setHeader('Content-Type', 'text/csv; charset=utf-8');
      res.setHeader('Content-Disposition', `attachment; filename="${fileName}"`);
      return res.send(firstCsv);
    }

    const fileName = `CGWB_${proj === 'ALL' ? 'All_Meta_Sheets' : META_TABS[proj]}.xlsx`;
    const buf = XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' });
    res.setHeader(
      'Content-Type',
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    );
    res.setHeader('Content-Disposition', `attachment; filename="${fileName}"`);
    res.send(buf);
  } catch (err) {
    res.status(500).send('Error exporting meta data: ' + err.message);
  }
});

// ---------------- RECORDS & EXCEL EXPORT ROUTES ----------------
app.post('/api/submit-record', checkAuth('user'), async (req, res) => {
  try {
    const {
      project_name,
      season,
      district,
      taluka,
      village,
      well_type,
      well_id,
      water_level,
      ec,
      temperature,
      latitude,
      longitude,
      target_lat,
      target_lon,
      entry_datetime,
      remarks
    } = req.body;

    const cleanProject = String(project_name || '').trim().toUpperCase();
    const users = await readSheetObjects('Users');
    const uRow = users.find((u) => String(u.id) === String(req.session.user.id));
    const assignedProj = (
      (uRow && uRow.assigned_project) ||
      req.session.user.assigned_project ||
      'ALL'
    ).trim().toUpperCase();

    if (assignedProj !== 'ALL' && cleanProject !== assignedProj) {
      return res.json({
        success: false,
        message: `Access Denied! You are currently assigned to project ${
          assignedProj === 'GWMR' ? 'Ground Water Monitoring' : assignedProj
        }.`
      });
    }

    if (!latitude || !longitude || Number.isNaN(parseFloat(latitude)) || Number.isNaN(parseFloat(longitude))) {
      return res.json({
        success: false,
        message: 'Please enable your location! Data cannot be submitted without live GPS.'
      });
    }

    const assignedLat = parseFloat(target_lat);
    const assignedLon = parseFloat(target_lon);
    const userLat = parseFloat(latitude);
    const userLon = parseFloat(longitude);

    if (!Number.isNaN(assignedLat) && !Number.isNaN(assignedLon)) {
      const distance = getDistanceInMeters(assignedLat, assignedLon, userLat, userLon);
      if (distance > 20) {
        return res.json({
          success: false,
          message: `Please Visit at Exact Location! You are ${Math.round(
            distance
          )} meters away from the site (Allowed: within 20 meters).`
        });
      }
    } else {
      return res.json({
        success: false,
        message: 'Assigned site coordinates missing. Please select a valid Well ID.'
      });
    }

    const records = await readSheetObjects('Records');
    const submitted_by = `${req.session.user.full_name} (${req.session.user.username})`;
    const displayProjName = cleanProject === 'GWMR' ? 'Ground Water Monitoring' : cleanProject;

    await appendSheetRow('Records', {
      id: getNextId(records),
      project_name: cleanProject,
      submitted_by,
      season: season || 'N/A',
      district: district || '',
      taluka: taluka || '',
      village: village || '',
      well_type: well_type || '',
      well_id: well_id || '',
      water_level: water_level || '',
      ec: ec || '',
      temperature: temperature || '',
      latitude: latitude || '',
      longitude: longitude || '',
      entry_datetime: entry_datetime || '',
      remarks: remarks || '',
      created_at: new Date().toISOString()
    });

    res.json({
      success: true,
      message: `${displayProjName} data successfully verified and saved from site location!`
    });
  } catch (err) {
    res.json({ success: false, message: 'Failed to save data: ' + err.message });
  }
});

async function getFilteredRecords({ project, from, to }) {
  const records = await readSheetObjects('Records');
  const filtered = records.filter((r) => {
    if (project && project !== 'ALL' && String(r.project_name || '').trim().toUpperCase() !== String(project).trim().toUpperCase()) return false;
    const entryDateStr = String(r.entry_datetime || '').slice(0, 10);
    if (from && (!entryDateStr || entryDateStr < from)) return false;
    if (to && (!entryDateStr || entryDateStr > to)) return false;
    return true;
  });
  return filtered.sort((a, b) => Number(b.id || 0) - Number(a.id || 0));
}

app.get('/api/records', checkAuth('admin'), async (req, res) => {
  try {
    const rows = await getFilteredRecords({});
    const cleanRows = rows.map(({ _rowNumber, ...rest }) => rest);
    res.json(cleanRows);
  } catch (err) {
    res.json([]);
  }
});

app.get('/api/export-excel', checkAuth('admin'), async (req, res) => {
  try {
    const { project, from, to } = req.query;
    const rows = await getFilteredRecords({ project, from, to });
    const cleanRows = rows.map(({ _rowNumber, ...rest }) => rest);

    const worksheet = XLSX.utils.json_to_sheet(cleanRows);
    const workbook = XLSX.utils.book_new();
    const sheetName =
      project && project !== 'ALL'
        ? project === 'GWMR'
          ? 'Ground_Water_Monitoring'
          : project
        : 'All_Projects';
    XLSX.utils.book_append_sheet(workbook, worksheet, sheetName);

    const fileName = `CGWB_${sheetName}_Report.xlsx`;
    const buf = XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' });
    res.setHeader(
      'Content-Type',
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    );
    res.setHeader('Content-Disposition', `attachment; filename="${fileName}"`);
    res.send(buf);
  } catch (err) {
    res.status(500).send('Error exporting Excel: ' + err.message);
  }
});

app.listen(PORT, async () => {
  console.log(`CGWB App running at: http://localhost:${PORT}`);
  await initGoogleSheetDatabase();
});
