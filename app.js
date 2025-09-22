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

function savePostToExcel({ title, content, images, video, author, createdAt }) {
  const wb = loadOrCreateWorkbook();

  // Zeile 1 = Überschrift, 2 = Inhalt, 3 = Bilder, 4 = Autor, 5 = Video
  const rows = [
    ['Überschrift', title || ''],
    ['Inhalt', content || ''],
    ['Bilder', (images || []).join(', ')],
    ['Autor', author || ''],
    ['Video', video || ''],
  ];

  const ws = xlsx.utils.aoa_to_sheet(rows);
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

    const title     = rows?.[0]?.[1] || '';
    const content   = rows?.[1]?.[1] || '';
    const imagesStr = rows?.[2]?.[1] || '';
    const author    = rows?.[3]?.[1] || '';
    const video     = rows?.[4]?.[1] || '';

    const images = imagesStr.split(',').map(s => s.trim()).filter(Boolean);
    return { id: name, title, content, images, author, video, sheetName: name };
  });

  posts.sort((a, b) => b.sheetName.localeCompare(a.sheetName));
  return posts;
}

function readPostById(id) {
  if (!fs.existsSync(EXCEL_FILE)) return null;
  const wb = xlsx.readFile(EXCEL_FILE);
  if (!wb.SheetNames.includes(id)) return null;
  const ws = wb.Sheets[id];
  const rows = xlsx.utils.sheet_to_json(ws, { header: 1, raw: true }) || [];

  const title     = rows?.[0]?.[1] || '';
  const content   = rows?.[1]?.[1] || '';
  const imagesStr = rows?.[2]?.[1] || '';
  const author    = rows?.[3]?.[1] || '';
  const video     = rows?.[4]?.[1] || '';

  const images = imagesStr.split(',').map(s => s.trim()).filter(Boolean);
  return { id, title, content, images, author, video };
}

// Optional: falls du im Editor später auch Video ändern willst.
function updatePostInExcel(id, { title, content, images, author, video }) {
  if (!fs.existsSync(EXCEL_FILE)) throw new Error('Excel-Datei nicht gefunden.');
  const current = readPostById(id);
  if (!current) throw new Error('Sheet/Beitrag existiert nicht: ' + id);

  const rows = [
    ['Überschrift', title ?? current.title ?? ''],
    ['Inhalt',      content ?? current.content ?? ''],
    ['Bilder',      (images ?? current.images ?? []).join(', ')],
    ['Autor',       author ?? current.author ?? ''],
    ['Video',       (typeof video === 'string' ? video : (current.video || ''))],
  ];
  const wb = xlsx.readFile(EXCEL_FILE);
  wb.Sheets[id] = xlsx.utils.aoa_to_sheet(rows);
  xlsx.writeFile(wb, EXCEL_FILE);
}


  


  function getAllPostsRaw() {
    if (!fs.existsSync(EXCEL_FILE)) return [];
    const wb = xlsx.readFile(EXCEL_FILE);
    return wb.SheetNames.map((name) => {
      const ws = wb.Sheets[name];
      const rows = xlsx.utils.sheet_to_json(ws, { header: 1, raw: true }) || [];
      const imagesStr = rows?.[2]?.[1] || '';
      const images = imagesStr.split(',').map(s => s.trim()).filter(Boolean);
      return { id: name, images };
    });
  }
  
  // Entfernt ein Blatt aus der Arbeitsmappe
  function removeSheetFromWorkbook(id) {
    if (!fs.existsSync(EXCEL_FILE)) throw new Error('Excel-Datei nicht gefunden.');
    const wb = xlsx.readFile(EXCEL_FILE);
    if (!wb.SheetNames.includes(id)) throw new Error('Beitrag existiert nicht: ' + id);
  
    // Blatt entfernen
    delete wb.Sheets[id];
    wb.SheetNames = wb.SheetNames.filter(n => n !== id);
  
    xlsx.writeFile(wb, EXCEL_FILE);
  }
  
  // Löscht Bilder, die nicht mehr in anderen Posts verwendet werden
  function deleteImagesIfUnreferenced(imagePaths = []) {
    const all = getAllPostsRaw(); // nach dem Entfernen des Blatts aufrufen!
    const stillUsed = new Set(all.flatMap(p => p.images));
    imagePaths.forEach(p => {
      if (!stillUsed.has(p)) {
        // p ist z.B. "/uploads/abc.png" -> in Dateisystem-Pfad umwandeln
        const diskPath = path.join(__dirname, p.replace(/^\//, ''));
        fs.unlink(diskPath, (err) => {
          if (err && err.code !== 'ENOENT') {
            console.warn('Konnte Bild nicht löschen:', diskPath, err.message);
          }
        });
      }
    });
  }
  
  function deletePostById(id, { removeImages = true } = {}) {
    if (!fs.existsSync(EXCEL_FILE)) throw new Error('Excel-Datei nicht gefunden.');
    const post = readPostById(id);
    if (!post) throw new Error('Beitrag existiert nicht: ' + id);
  
    // 1) Blatt entfernen
    removeSheetFromWorkbook(id);
  
    // 2) Optional Bilder löschen, falls sie nirgends sonst referenziert sind
    if (removeImages && post.images?.length) {
      deleteImagesIfUnreferenced(post.images);
    }
  }
  


// ---------- Routen ----------

// Beitrag löschen (Form-POST)
app.post('/admin/delete/:id', requireAuth, (req, res) => {
  try {
    const id = req.params.id;
    // Checkbox aus dem Formular: removeImages = 'on' oder undefined
    const removeImages = req.body?.removeImages === 'on';
    deletePostById(id, { removeImages });
    return res.redirect('/admin/edit?deleted=1');
  } catch (err) {
    console.error('Delete error:', err);
    return res.redirect('/admin/edit?error=1');
  }
});


// Liste & Editor-UI
app.get('/admin/edit', requireAuth, (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'edit.html'));
});

// Einzelansicht-Route optional (Deep-Link)
app.get('/admin/edit/:id', requireAuth, (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'edit.html'));
});


app.get('/api/posts', (req, res) => {
    try {
      const posts = readAllPosts();
      res.json(posts);
    } catch (err) {
      console.error(err);
      res.status(500).json({ error: 'Konnte Beiträge nicht laden.' });
    }
  });

  // Update eines bestehenden Beitrags
app.post('/admin/update/:id', requireAuth, upload.array('newImages', 7), (req, res) => {
  try {
    const id = req.params.id;
    // existingImages[] kommt aus dem Formular (Checkboxen / hidden inputs)
    let existingImages = req.body.existingImages || [];
    if (!Array.isArray(existingImages)) existingImages = existingImages ? [existingImages] : [];

    // neu hochgeladene Dateien
    const uploaded = (req.files || []).map(f => '/uploads/' + f.filename);
    const allImages = [...existingImages, ...uploaded];

    const { title, content } = req.body;

    // Max 7 erzwingen (falls Frontend umgangen)
    const images = allImages.slice(0, 7);

    updatePostInExcel(id, { title, content, images });
    res.redirect('/admin/edit?updated=1&id=' + encodeURIComponent(id));
  } catch (err) {
    console.error('Update error:', err);
    res.redirect('/admin/edit?error=1');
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
// Post speichern: 1 Bild + 1 Video
// Post speichern: bis zu 7 Bilder + 1 Video
app.post('/admin/create', requireAuth, upload.fields([
  { name: 'images', maxCount: 7 },
  { name: 'video',  maxCount: 1 }
]), (req, res) => {
  try {
    const { title, content, author } = req.body;
    const createdAt = new Date();

    const imageFiles = (req.files?.images || []).map(f => '/uploads/' + f.filename);
    const videoFiles = (req.files?.video  || []).map(f => '/uploads/' + f.filename);

    const images = imageFiles.slice(0, 7); // Safety
    const video  = videoFiles[0] || '';    // optional

    savePostToExcel({ title, content, images, video, author, createdAt });
    res.redirect('/admin/create?saved=1');
  } catch (err) {
    console.error('Create error:', err);
    res.redirect('/admin/create?error=1');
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
