const express = require('express');
const multer = require('multer');
const ExcelJS = require('exceljs');
const sqlite3 = require('sqlite3').verbose();
const cors = require('cors');
const fs = require('fs');

const app = express();
app.use(cors());
app.use(express.json());

app.get('/', (req, res) => {
  res.json({ message: 'Import/Export Service' });
});

const upload = multer({ dest: 'uploads/' });
const db = new sqlite3.Database('./data.db');

db.run(`CREATE TABLE IF NOT EXISTS records (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  name TEXT,
  email TEXT,
  age INTEGER,
  created_at TEXT DEFAULT CURRENT_TIMESTAMP
)`);

app.post('/api/import/excel', upload.single('file'), async (req, res) => {
  try {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(req.file.path);
    const worksheet = workbook.getWorksheet(1);
    const rows = [];
    worksheet.eachRow((row, number) => {
      if (number > 1) rows.push({ name: row.getCell(1).value, email: row.getCell(2).value, age: row.getCell(3).value });
    });
    const stmt = db.prepare('INSERT INTO records (name, email, age) VALUES (?, ?, ?)');
    rows.forEach(r => stmt.run(r.name, r.email, r.age));
    stmt.finalize();
    fs.unlinkSync(req.file.path);
    res.json({ imported: rows.length });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.get('/api/export/excel', async (req, res) => {
  db.all('SELECT * FROM records', [], async (err, rows) => {
    if (err) return res.status(500).json({ error: err.message });
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('Data');
    worksheet.addRow(['ID', 'Name', 'Email', 'Age', 'Created']);
    rows.forEach(r => worksheet.addRow([r.id, r.name, r.email, r.age, r.created_at]));
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename=data.xlsx');
    await workbook.xlsx.write(res);
    res.end();
  });
});

app.get('/api/records', (req, res) => {
  db.all('SELECT * FROM records', [], (err, rows) => res.json(rows));
});

app.get('/health', (req, res) => res.json({ status: 'healthy' }));
app.listen(3000, () => console.log('Server running on port 3000'));
