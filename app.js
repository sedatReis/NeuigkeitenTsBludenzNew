// server.js
// Express-Server mit ausgelagerten HTML-Dateien im public-Ordner

const express = require('express');
const session = require('express-session');
const multer = require('multer');
const path = require('path');
const fs = require('fs');
const xlsx = require('xlsx');

const app = express();
const PORT = process.env.PORT || 3000;

// ---------- Konfiguration ----------
const ADMIN_USER = 'admin';
const ADMIN_PASS = 'admin';
const UPLOAD_DIR = path.join(__dirname, 'uploads');
const EXCEL_FILE = path.join(__dirname, 'posts.xlsx');

if (!fs.existsSync(UPLOAD_DIR)) {
  fs.mkdirSync(UPLOAD_DIR, { recursive: true });
}

// Multer Storage-Konfiguration
const storage = multer.diskStorage({
  destination: (req, file, cb) => cb(null, UPLOAD_DIR),
  filename: (req, file, cb) => {
    const unique = Date.now() + '-' + Math.round(Math.random() * 1e9);
    const ext = path.extname(file.originalname);
    cb(null, unique + ext);
  }
});
const upload = multer({ storage });

app.use(express.urlencoded({ extended: true }));
app.use('/uploads', express.static(UPLOAD_DIR));
app.use(express.static(path.join(__dirname, 'public')));

app.use(
  session({
    secret: process.env.SESSION_SECRET || 'super-secret',
    resave: false,
    saveUninitialized: false,
    cookie: { maxAge: 1000 * 60 * 60 } // 1 Stunde
  })
);

// ---------- Hilfsfunktionen ----------
function isAuthed(req) {
  return req.session && req.session.user === ADMIN_USER;
}

function requireAuth(req, res, next) {
  if (isAuthed(req)) return next();
  res.redirect('/admin');
}

function formatSheetName(date = new Date()) {
  const pad = (n) => String(n).padStart(2, '0');
  return (
    date.getFullYear() +
    '-' + pad(date.getMonth() + 1) +
    '-' + pad(date.getDate()) +
    '_' + pad(date.getHours()) +
    '-' + pad(date.getMinutes()) +
    '-' + pad(date.getSeconds())
  );
}

function loadOrCreateWorkbook() {
  if (fs.existsSync(EXCEL_FILE)) {
    return xlsx.readFile(EXCEL_FILE);
  }
  return xlsx.utils.book_new();
}

function savePostToExcel({ title, content, images, createdAt }) {
    const wb = loadOrCreateWorkbook();
  
    // Zeile 1 = Überschrift, Zeile 2 = Inhalt, Zeile 3 = Bildpfade
    const rows = [
      ['Überschrift', title || ''],
      ['Inhalt', content || ''],
      ['Bilder', (images || []).join(', ')], // mehrere Bilder als kommagetrennte Liste
    ];
  
    const ws = xlsx.utils.aoa_to_sheet(rows);
  
    // Sheet-Name = Zeitstempel (max 31 Zeichen wegen Excel-Limit)
    const sheetName = formatSheetName(createdAt).slice(0, 31);
  
    xlsx.utils.book_append_sheet(wb, ws, sheetName);
    xlsx.writeFile(wb, EXCEL_FILE);
  
    return sheetName;
  }
  
  function readAllPosts() {
    if (!fs.existsSync(EXCEL_FILE)) return [];
  
    const wb = xlsx.readFile(EXCEL_FILE);
    const posts = wb.SheetNames.map((name) => {
      const ws = wb.Sheets[name];
      const rows = xlsx.utils.sheet_to_json(ws, { header: 1, raw: true }) || [];
  
      const title = rows?.[0]?.[1] || '';   // Zeile 1, Spalte B
      const content = rows?.[1]?.[1] || ''; // Zeile 2, Spalte B
      const imagesStr = rows?.[2]?.[1] || '';// Zeile 3, Spalte B
      const images = imagesStr
        .split(',')
        .map(s => s.trim())
        .filter(Boolean);
  
      return {
        id: name,            // Sheet-Name = ID/Zeitstempel
        title,
        content,
        images,
        sheetName: name
      };
    });
  
    // Nach Zeitstempel absteigend (neueste oben)
    posts.sort((a, b) => b.sheetName.localeCompare(a.sheetName));
    return posts;
  }

  function readPostById(id) {
    if (!fs.existsSync(EXCEL_FILE)) return null;
    const wb = xlsx.readFile(EXCEL_FILE);
  
    if (!wb.SheetNames.includes(id)) return null;
    const ws = wb.Sheets[id];
    const rows = xlsx.utils.sheet_to_json(ws, { header: 1, raw: true }) || [];
  
    const title = rows?.[0]?.[1] || '';
    const content = rows?.[1]?.[1] || '';
    const imagesStr = rows?.[2]?.[1] || '';
    const images = imagesStr.split(',').map(s => s.trim()).filter(Boolean);
  
    return { id, title, content, images };
  }
  



// ---------- Routen ----------

app.get('/api/posts', (req, res) => {
    try {
      const posts = readAllPosts();
      res.json(posts);
    } catch (err) {
      console.error(err);
      res.status(500).json({ error: 'Konnte Beiträge nicht laden.' });
    }
  });
  
  // --- Seite zum Anzeigen der Beiträge ---
  app.get('/posts', (req, res) => {
    res.sendFile(path.join(__dirname, 'public', 'posts.html'));
  });

app.get('/', (req, res) => {
  res.redirect('/admin');
});

// Login-Form
app.get('/admin', (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'login.html'));
});

// Login-Handling
app.post('/admin', (req, res) => {
  const { username, password } = req.body;
  if (username === ADMIN_USER && password === ADMIN_PASS) {
    req.session.user = ADMIN_USER;
    return res.redirect('/admin/create?login=1'); // <— Erfolgshinweis
  }
  res.redirect('/admin?error=1');
});

// Logout-Route (optional mit Info):
app.get('/logout', (req, res) => {
  req.session.destroy(() => res.redirect('/admin?loggedout=1'));
});

// Formular zur Beitragserstellung
app.get('/admin/create', requireAuth, (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'create.html'));
});

// Post speichern
// Post speichern
app.post('/admin/create', requireAuth, upload.array('images', 7), (req, res) => {
  try {
    const { title, content } = req.body;
    const createdAt = new Date();
    const images = (req.files || []).map(f => '/uploads/' + f.filename);

    savePostToExcel({ title, content, images, createdAt });
    res.redirect('/admin/create?saved=1');  // Erfolg
  } catch (err) {
    console.error('Create error:', err);
    res.redirect('/admin/create?error=1');  // Fehler-Rückmeldung
  }
});
  
// Post einzeln anschauen
  app.get('/api/posts/:id', (req, res) => {
    try {
      const post = readPostById(req.params.id);
      if (!post) return res.status(404).json({ error: 'Beitrag nicht gefunden.' });
      res.json(post);
    } catch (e) {
      console.error(e);
      res.status(500).json({ error: 'Konnte Beitrag nicht laden.' });
    }
  });


  // schicke die HTML-Datei für beide Varianten:
app.get('/post', (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'post.html'));
});
app.get('/post/:id', (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'post.html'));
});

  

app.listen(PORT, () => console.log(`Server läuft auf http://localhost:${PORT}`));
