const express = require('express');
const sqlite3 = require('sqlite3').verbose();
const bcrypt = require('bcryptjs');
const session = require('express-session');
const path = require('path');
const fs = require('fs');
const XLSX = require('xlsx');

const app = express();
app.set('trust proxy', 1);
const PORT = 3000;

app.use(express.json());
app.use(express.urlencoded({ extended: true }));
app.use(session({
  secret: 'cgwb_local_secret_key_2026',
  resave: false,
  saveUninitialized: false
}));
app.use(express.static(path.join(__dirname, 'public')));

// Global Meta Data Arrays in Memory
let gwmrMetaWells = [];
let pibMetaWells = [];
let nhpMetaWells = [];

function mapRowToWell(r, projectName) {
  const cleanRow = {};
  Object.keys(r).forEach(k => {
    cleanRow[k.trim().toLowerCase()] = String(r[k] ?? '').trim();
  });

  const getVal = (keys) => {
    for (let k of keys) {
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
  const csvPath = path.join(__dirname, 'GWMR Meta Data.csv');
  if (!fs.existsSync(csvPath)) {
    console.log('Warning: GWMR Meta Data.csv not found in root folder.');
    return;
  }
  try {
    const workbook = XLSX.readFile(csvPath);
    const sheetName = workbook.SheetNames[0];
    const rows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { defval: '' });
    gwmrMetaWells = rows
      .map(r => mapRowToWell(r, 'GWMR'))
      .filter(w => w.well_id && w.latitude && w.longitude);
    console.log(`Memory Loaded: ${gwmrMetaWells.length} Ground Water Monitoring (GWMR) wells ready!`);
  } catch (err) {
    console.log('Error reading GWMR CSV:', err.message);
  }
}

function loadPibNhpExcelMemory() {
  const excelPath = path.join(__dirname, 'NHP-PIB Meta data.xlsx');
  if (!fs.existsSync(excelPath)) {
    console.log('Warning: NHP-PIB Meta data.xlsx not found in root folder!');
    return;
  }
  try {
    const workbook = XLSX.readFile(excelPath);

    if (workbook.SheetNames.includes('PIB')) {
      const pibRows = XLSX.utils.sheet_to_json(workbook.Sheets['PIB'], { defval: '' });
      pibMetaWells = pibRows
        .map(r => mapRowToWell(r, 'PIB'))
        .filter(w => w.well_id && w.latitude && w.longitude);
      console.log(`Memory Loaded: ${pibMetaWells.length} PIB wells ready!`);
    }

    if (workbook.SheetNames.includes('NHP')) {
      const nhpRows = XLSX.utils.sheet_to_json(workbook.Sheets['NHP'], { defval: '' });
      nhpMetaWells = nhpRows
        .map(r => mapRowToWell(r, 'NHP'))
        .filter(w => w.well_id && w.latitude && w.longitude);
      console.log(`Memory Loaded: ${nhpMetaWells.length} NHP wells ready!`);
    }
  } catch (err) {
    console.log('Error reading NHP-PIB Meta data.xlsx:', err.message);
  }
}

loadGwmrCsvMemory();
loadPibNhpExcelMemory();

const db = new sqlite3.Database('./cgwb_data.db', (err) => {
  if (err) console.error(err.message);
  else console.log('SQLite Database Connected!');
});

db.serialize(() => {
  db.run(`CREATE TABLE IF NOT EXISTS users (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    username TEXT UNIQUE,
    password TEXT,
    plain_password TEXT,
    role TEXT,
    full_name TEXT,
    designation TEXT,
    email TEXT,
    mobile TEXT,
    assigned_project TEXT
  )`);

  db.run(`ALTER TABLE users ADD COLUMN plain_password TEXT`, (err) => {
    // Ignore duplicate column error if already exists
  });

  db.run(`CREATE TABLE IF NOT EXISTS wells (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    project_name TEXT,
    well_id TEXT UNIQUE,
    district TEXT,
    taluka TEXT,
    village TEXT,
    well_type TEXT,
    latitude TEXT,
    longitude TEXT,
    created_by TEXT,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
  )`);

  db.run(`CREATE TABLE IF NOT EXISTS records (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    project_name TEXT,
    submitted_by TEXT,
    season TEXT,
    district TEXT,
    taluka TEXT,
    village TEXT,
    well_type TEXT,
    well_id TEXT,
    water_level TEXT,
    ec TEXT,
    temperature TEXT,
    latitude TEXT,
    longitude TEXT,
    entry_datetime TEXT,
    remarks TEXT,
    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
  )`);

  const adminHash = bcrypt.hashSync('admin123', 10);
  db.run(
    `INSERT OR IGNORE INTO users (username, password, plain_password, role, full_name, designation, email, mobile, assigned_project) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)`,
    ['admin', adminHash, 'admin123', 'admin', 'Main Administrator', 'Admin - CGWB', 'admin@cgwb.gov.in', '9999999999', 'ALL']
  );
});

function getDistanceInMeters(lat1, lon1, lat2, lon2) {
  const R = 6371000;
  const toRad = (deg) => (deg * Math.PI) / 180;
  const dLat = toRad(lat2 - lat1);
  const dLon = toRad(lon2 - lon1);
  const a =
    Math.sin(dLat / 2) * Math.sin(dLat / 2) +
    Math.cos(toRad(lat1)) * Math.cos(toRad(lat2)) *
    Math.sin(dLon / 2) * Math.sin(dLon / 2);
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

app.get('/', (req, res) => {
  if (req.session.user) {
    return res.redirect(req.session.user.role === 'admin' ? '/admin' : '/user');
  }
  res.sendFile(path.join(__dirname, 'public', 'login.html'));
});

app.post('/login', (req, res) => {
  const { username, password } = req.body;
  db.get(`SELECT * FROM users WHERE username = ?`, [username], (err, user) => {
    if (!user || !bcrypt.compareSync(password, user.password)) {
      return res.json({ success: false, message: 'Invalid Username or Password!' });
    }
    req.session.user = {
      id: user.id,
      username: user.username,
      role: user.role,
      full_name: user.full_name,
      designation: user.designation,
      email: user.email,
      mobile: user.mobile,
      assigned_project: (user.assigned_project || 'ALL').trim()
    };
    res.json({ success: true, role: user.role });
  });
});

app.get('/logout', (req, res) => {
  req.session.destroy();
  res.redirect('/');
});

app.get('/admin', checkAuth('admin'), (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'admin.html'));
});

app.get('/user', checkAuth('user'), (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'user.html'));
});

app.get('/api/me', (req, res) => {
  if (!req.session.user) return res.status(401).json({ error: 'Not logged in' });
  db.get(`SELECT id, username, role, full_name, designation, email, mobile, assigned_project FROM users WHERE id = ?`, [req.session.user.id], (err, freshUser) => {
    if (freshUser) {
      req.session.user.assigned_project = (freshUser.assigned_project || 'ALL').trim();
      return res.json(req.session.user);
    }
    res.json(req.session.user);
  });
});

app.post('/api/create-user', checkAuth('admin'), (req, res) => {
  const { username, password, full_name, designation, email, mobile, assigned_project } = req.body;
  const hash = bcrypt.hashSync(password, 10);
  db.run(
    `INSERT INTO users (username, password, plain_password, role, full_name, designation, email, mobile, assigned_project) VALUES (?, ?, ?, 'user', ?, ?, ?, ?, ?)`,
    [username, hash, password, full_name, designation, email, mobile, assigned_project],
    function (err) {
      if (err) return res.json({ success: false, message: 'Username already exists!' });
      res.json({
        success: true,
        message: `New User Created! Username: ${username} | Password: ${password}`
      });
    }
  );
});

app.post('/api/update-user-project', checkAuth('admin'), (req, res) => {
  const { user_id, assigned_project } = req.body;
  if (!user_id || !assigned_project) {
    return res.json({ success: false, message: 'User and project are required.' });
  }
  db.run(
    `UPDATE users SET assigned_project = ? WHERE id = ? AND role = 'user'`,
    [assigned_project.trim(), user_id],
    function (err) {
      if (err || this.changes === 0) {
        return res.json({ success: false, message: 'Could not update user project.' });
      }
      res.json({ success: true, message: `User assigned project updated to ${assigned_project === 'GWMR' ? 'Ground Water Monitoring' : assigned_project}!` });
    }
  );
});

app.get('/api/users', checkAuth('admin'), (req, res) => {
  db.all(
    `SELECT id, username, plain_password, full_name, designation, email, mobile, role, assigned_project FROM users WHERE role = 'user' ORDER BY id DESC`,
    [],
    (err, rows) => {
      res.json(rows || []);
    }
  );
});

// Helper: Check if Well ID already exists anywhere across all projects & meta sheets
function findExistingWellId(wellIdToCheck, callback) {
  const target = String(wellIdToCheck || '').trim().toLowerCase();
  if (!target) return callback(null);

  const allMemorySets = [
    { list: gwmrMetaWells, label: 'Ground Water Monitoring (GWMR)' },
    { list: pibMetaWells, label: 'PIB' },
    { list: nhpMetaWells, label: 'NHP' }
  ];

  for (const group of allMemorySets) {
    const found = group.list.find(w => String(w.well_id || '').trim().toLowerCase() === target);
    if (found) {
      return callback({ well_id: found.well_id, source: group.label });
    }
  }

  db.get(
    `SELECT well_id, project_name FROM wells WHERE lower(trim(well_id)) = ?`,
    [target],
    (err, row) => {
      if (row) {
        const projLabel = row.project_name === 'GWMR' ? 'Ground Water Monitoring' : row.project_name;
        return callback({ well_id: row.well_id, source: projLabel });
      }
      callback(null);
    }
  );
}

const VALID_PROJECTS = ['PIB', 'NHP', 'GWMR', 'NAQUIM'];

// Admin & Logged-in User: Create a new Well ID with project assignment & global uniqueness check
app.post('/api/create-well', checkLoggedIn, (req, res) => {
  const { project_name, well_id, district, taluka, village, well_type, latitude, longitude } = req.body;

  if (!project_name || !well_id || !district || !taluka || !village || !latitude || !longitude) {
    return res.json({ success: false, message: 'Please fill all required Well fields (Project, Well ID, District, Taluka, Village, Latitude, Longitude).' });
  }

  const cleanProj = String(project_name).trim().toUpperCase();
  if (!VALID_PROJECTS.includes(cleanProj)) {
    return res.json({ success: false, message: 'Invalid project selected.' });
  }

  const proceedCreateWell = (assignedProj) => {
    if (req.session.user.role !== 'admin' && assignedProj !== 'ALL' && cleanProj !== assignedProj) {
      const label = assignedProj === 'GWMR' ? 'Ground Water Monitoring' : assignedProj;
      return res.json({
        success: false,
        message: `Access Denied! You can only create Well IDs in your assigned project (${label}).`
      });
    }

    const trimmedWellId = String(well_id).trim();

    findExistingWellId(trimmedWellId, (existing) => {
      if (existing) {
        return res.json({
          success: false,
          message: `Duplicate Well ID Blocked! Well ID "${existing.well_id}" already exists in ${existing.source}. Well ID must be 100% unique.`
        });
      }

      const cleanWell = {
        project_name: cleanProj,
        well_id: trimmedWellId,
        district: district.trim(),
        taluka: taluka.trim(),
        village: village.trim(),
        well_type: (well_type || 'Bore Well').trim(),
        latitude: String(latitude).trim(),
        longitude: String(longitude).trim(),
        created_by: req.session.user.username
      };

      db.run(
        `INSERT INTO wells (project_name, well_id, district, taluka, village, well_type, latitude, longitude, created_by)
         VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)`,
        [
          cleanWell.project_name, cleanWell.well_id, cleanWell.district, cleanWell.taluka,
          cleanWell.village, cleanWell.well_type, cleanWell.latitude, cleanWell.longitude, cleanWell.created_by
        ],
        function (err) {
          if (err) {
            if (err.message && err.message.includes('UNIQUE')) {
              return res.json({
                success: false,
                message: `Duplicate Well ID Blocked! "${cleanWell.well_id}" already exists.`
              });
            }
            return res.json({ success: false, message: 'Error saving new Well ID: ' + err.message });
          }

          if (cleanWell.project_name === 'GWMR') gwmrMetaWells.unshift(cleanWell);
          else if (cleanWell.project_name === 'PIB') pibMetaWells.unshift(cleanWell);
          else if (cleanWell.project_name === 'NHP') nhpMetaWells.unshift(cleanWell);

          const projDisplay = cleanWell.project_name === 'GWMR' ? 'Ground Water Monitoring' : cleanWell.project_name;
          res.json({
            success: true,
            well: cleanWell,
            message: `Unique Well ID "${cleanWell.well_id}" created and added to ${projDisplay}!`
          });
        }
      );
    });
  };

  if (req.session.user.role === 'admin') {
    return proceedCreateWell('ALL');
  }

  db.get(`SELECT assigned_project FROM users WHERE id = ?`, [req.session.user.id], (err, uRow) => {
    const assignedProj = ((uRow && uRow.assigned_project) || req.session.user.assigned_project || 'ALL').trim().toUpperCase();
    proceedCreateWell(assignedProj);
  });
});

app.get('/api/well-counts', checkAuth('admin'), (req, res) => {
  db.all(`SELECT project_name, COUNT(*) as db_count FROM wells GROUP BY project_name`, [], (err, rows) => {
    const dbMap = {};
    (rows || []).forEach(r => {
      dbMap[r.project_name] = r.db_count;
    });

    const counts = {
      PIB: pibMetaWells.length + (dbMap['PIB'] || 0),
      NHP: nhpMetaWells.length + (dbMap['NHP'] || 0),
      GWMR: gwmrMetaWells.length + (dbMap['GWMR'] || 0),
      NAQUIM: (dbMap['NAQUIM'] || 0)
    };
    counts.TOTAL = counts.PIB + counts.NHP + counts.GWMR + counts.NAQUIM;
    res.json(counts);
  });
});

app.get('/api/wells', (req, res) => {
  const { project } = req.query;
  let query = `SELECT * FROM wells`;
  const params = [];
  if (project) {
    query += ` WHERE project_name = ?`;
    params.push(project);
  }
  query += ` ORDER BY id DESC`;

  db.all(query, params, (err, dbRows) => {
    const customWells = dbRows || [];
    if (project === 'GWMR') return res.json([...customWells, ...gwmrMetaWells]);
    if (project === 'PIB') return res.json([...customWells, ...pibMetaWells]);
    if (project === 'NHP') return res.json([...customWells, ...nhpMetaWells]);
    if (project) return res.json(customWells);

    res.json([...customWells, ...gwmrMetaWells, ...pibMetaWells, ...nhpMetaWells]);
  });
});

app.post('/api/submit-record', checkAuth('user'), (req, res) => {
  const {
    project_name, season, district, taluka, village,
    well_type, well_id, water_level, ec, temperature, latitude,
    longitude, target_lat, target_lon, entry_datetime, remarks
  } = req.body;

  db.get(`SELECT assigned_project FROM users WHERE id = ?`, [req.session.user.id], (err, uRow) => {
    const assignedProj = ((uRow && uRow.assigned_project) || req.session.user.assigned_project || 'ALL').trim();
    if (assignedProj !== 'ALL' && project_name !== assignedProj) {
      return res.json({
        success: false,
        message: `Access Denied! You are currently assigned to project ${assignedProj === 'GWMR' ? 'Ground Water Monitoring' : assignedProj}.`
      });
    }

    if (!latitude || !longitude || isNaN(parseFloat(latitude)) || isNaN(parseFloat(longitude))) {
      return res.json({
        success: false,
        message: 'Please enable your location! Data cannot be submitted without live GPS.'
      });
    }

    const assignedLat = parseFloat(target_lat);
    const assignedLon = parseFloat(target_lon);
    const userLat = parseFloat(latitude);
    const userLon = parseFloat(longitude);

    if (!isNaN(assignedLat) && !isNaN(assignedLon)) {
      const distance = getDistanceInMeters(assignedLat, assignedLon, userLat, userLon);
      if (distance > 20) {
        return res.json({
          success: false,
          message: `Please Visit at Exact Location! You are ${Math.round(distance)} meters away from the site (Allowed: within 20 meters).`
        });
      }
    } else {
      return res.json({
        success: false,
        message: 'Assigned site coordinates missing. Please select a valid Well ID.'
      });
    }

    const submitted_by = `${req.session.user.full_name} (${req.session.user.username})`;
    const displayProjName = project_name === 'GWMR' ? 'Ground Water Monitoring' : project_name;

    db.run(
      `INSERT INTO records (project_name, submitted_by, season, district, taluka, village, well_type, well_id, water_level, ec, temperature, latitude, longitude, entry_datetime, remarks)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`,
      [
        project_name, submitted_by, season || 'N/A', district, taluka, village,
        well_type, well_id, water_level, ec || '', temperature || '',
        latitude, longitude, entry_datetime, remarks || ''
      ],
      function (err) {
        if (err) return res.json({ success: false, message: 'Failed to save data.' });
        res.json({ success: true, message: `${displayProjName} data successfully verified and saved from site location!` });
      }
    );
  });
});

app.get('/api/records', checkAuth('admin'), (req, res) => {
  db.all(`SELECT * FROM records ORDER BY id DESC`, [], (err, rows) => {
    res.json(rows || []);
  });
});

app.get('/api/export-excel', checkAuth('admin'), (req, res) => {
  const { project, from, to } = req.query;
  let query = `SELECT * FROM records WHERE 1=1`;
  const params = [];

  if (project && project !== 'ALL') {
    query += ` AND project_name = ?`;
    params.push(project);
  }
  if (from) {
    query += ` AND date(entry_datetime) >= date(?)`;
    params.push(from);
  }
  if (to) {
    query += ` AND date(entry_datetime) <= date(?)`;
    params.push(to);
  }
  query += ` ORDER BY id DESC`;

  db.all(query, params, (err, rows) => {
    const worksheet = XLSX.utils.json_to_sheet(rows || []);
    const workbook = XLSX.utils.book_new();
    const sheetName = project && project !== 'ALL' ? (project === 'GWMR' ? 'Ground_Water_Monitoring' : project) : 'All_Projects';
    XLSX.utils.book_append_sheet(workbook, worksheet, sheetName);

    const fileName = `CGWB_${sheetName}_Report.xlsx`;
    const filePath = path.join(__dirname, fileName);
    XLSX.writeFile(workbook, filePath);
    res.download(filePath);
  });
});

app.listen(PORT, () => {
  console.log(`CGWB App running at: http://localhost:${PORT}`);
});
