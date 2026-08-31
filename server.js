const express = require('express');
const path = require('path');
const jwt = require('jsonwebtoken');
const cookieParser = require('cookie-parser');
const ExcelJS = require('exceljs');
const { localPool, remotePool } = require('./db');
require('dotenv').config();

const app = express();

// Parse JSON & URL-encoded bodies
app.use(express.json());
app.use(express.urlencoded({ extended: true }));
app.use(cookieParser());
app.use(express.static(path.join(__dirname, 'public')));

// Fallback for malformed JSON payloads
app.use((err, req, res, next) => {
  if (err instanceof SyntaxError && err.status === 400 && 'body' in err) {
    return res.status(400).json({ error: 'Malformed JSON payload.' });
  }
  next();
});

// Helper: Sanitize string input
const sanitizeInput = (str) => {
  if (typeof str !== 'string') return '';
  return str.replace(/[\u00A0\u200B-\u200D\uFEFF]/g, '').trim().toLowerCase();
};

// ---------------- JWT AUTH MIDDLEWARE ----------------

const authenticateToken = (req, res, next) => {
  const token = req.cookies.token;
  if (!token) {
    return res.status(401).json({ error: 'Unauthorized. Please log in.' });
  }

  jwt.verify(token, process.env.JWT_SECRET, (err, user) => {
    if (err) {
      return res.status(403).json({ error: 'Session expired or invalid token.' });
    }
    req.user = user;
    next();
  });
};

// ---------------- AUTH ROUTES (PLAIN TEXT - NO HASHING) ----------------

app.post('/api/register', async (req, res) => {
  const { email, password } = req.body;

  if (!email || !password) {
    return res.status(400).json({ error: 'Email and password are required.' });
  }

  const normalizedEmail = sanitizeInput(email);

  try {
    // Store password directly as plain text
    const result = await localPool.query(
      'INSERT INTO users (email, password_hash) VALUES ($1, $2) RETURNING id, email',
      [normalizedEmail, password]
    );

    console.log(`[REGISTER SUCCESS] Created ID: ${result.rows[0].id} | Email: ${normalizedEmail}`);
    res.status(201).json({ message: 'User registered successfully', user: result.rows[0] });
  } catch (err) {
    if (err.code === '23505') {
      return res.status(400).json({ error: 'User with this email already exists.' });
    }
    console.error('[REGISTER ERROR]', err);
    res.status(500).json({ error: 'Server error during registration.' });
  }
});

app.post('/api/login', async (req, res) => {
  const { email, password } = req.body;

  if (!email || !password) {
    return res.status(400).json({ error: 'Email and password are required.' });
  }

  const normalizedEmail = sanitizeInput(email);

  try {
    const result = await localPool.query('SELECT * FROM users WHERE email = $1', [normalizedEmail]);

    if (result.rows.length === 0) {
      console.warn(`[LOGIN FAIL] Email not found: "${normalizedEmail}"`);
      return res.status(400).json({ error: 'Invalid email or password' });
    }

    const user = result.rows[0];

    // Direct plain-text string comparison
    if (user.password_hash !== password) {
      console.warn(`[LOGIN FAIL] Password mismatch for: "${normalizedEmail}"`);
      return res.status(400).json({ error: 'Invalid email or password' });
    }

    // Issue JWT Token
    const token = jwt.sign(
      { id: user.id, email: user.email },
      process.env.JWT_SECRET,
      { expiresIn: '24h' }
    );

    res.cookie('token', token, {
      httpOnly: true,
      secure: process.env.NODE_ENV === 'production',
      sameSite: 'lax',
      maxAge: 24 * 60 * 60 * 1000,
    });

    console.log(`[LOGIN SUCCESS] User logged in: ${user.email}`);
    res.json({ message: 'Login successful' });
  } catch (err) {
    console.error('[LOGIN ERROR]', err);
    res.status(500).json({ error: 'Internal server error during authentication.' });
  }
});

app.get('/api/me', authenticateToken, (req, res) => {
  res.json({ user: req.user });
});

app.post('/api/logout', (req, res) => {
  res.clearCookie('token');
  res.json({ message: 'Logged out successfully' });
});

// ---------------- DATA & EXCEL ROUTES (REMOTE DATABASE) ----------------

const SQL_QUERY = `
  WITH srv AS (
    SELECT storeno, acode, matcode, matsubcode, SUM(qtyr) AS qtyr
    FROM pmssrvd
    GROUP BY storeno, acode, matcode, matsubcode
  ),
  siv AS (
    SELECT storeno, acode, matcode, matsubcode, SUM(qtyi) AS qtyi
    FROM pmssivd
    GROUP BY storeno, acode, matcode, matsubcode
  )
  SELECT
    s.storeno,
    s.acode,
    s.matcode,
    s.matsubcode,
    s.qtyr,
    COALESCE(si.qtyi, 0) as qtyi
  FROM srv AS s 
  LEFT OUTER JOIN siv AS si 
      ON s.storeno = si.storeno 
     AND s.acode = si.acode 
     AND s.matcode = si.matcode 
     AND s.matsubcode = si.matsubcode
`;

app.get('/api/inventory', authenticateToken, async (req, res) => {
  try {
    const result = await remotePool.query(SQL_QUERY);
    res.json(result.rows);
  } catch (err) {
    console.error('[INVENTORY ERROR]', err);
    res.status(500).json({ error: err.message });
  }
});

app.get('/api/export-excel', authenticateToken, async (req, res) => {
  try {
    const result = await remotePool.query(SQL_QUERY);

    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('Inventory Summary');

    worksheet.columns = [
      { header: 'Store No', key: 'storeno', width: 15 },
      { header: 'A-Code', key: 'acode', width: 15 },
      { header: 'Material Code', key: 'matcode', width: 20 },
      { header: 'Material Sub-Code', key: 'matsubcode', width: 20 },
      { header: 'Received Quantity (qtyr)', key: 'qtyr', width: 25 },
      { header: 'Issued Quantity (qtyi)', key: 'qtyi', width: 25 },
    ];

    worksheet.getRow(1).font = { bold: true, color: { argb: 'FFFFFF' } };
    worksheet.getRow(1).fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: '1E40AF' },
    };

    result.rows.forEach((row) => {
      worksheet.addRow({
        storeno: row.storeno,
        acode: row.acode,
        matcode: row.matcode,
        matsubcode: row.matsubcode,
        qtyr: Number(row.qtyr) || 0,
        qtyi: Number(row.qtyi) || 0,
      });
    });

    res.setHeader(
      'Content-Type',
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    );
    res.setHeader(
      'Content-Disposition',
      `attachment; filename=inventory_report_${Date.now()}.xlsx`
    );

    await workbook.xlsx.write(res);
    res.end();
  } catch (err) {
    console.error('[EXCEL EXPORT ERROR]', err);
    res.status(500).json({ error: err.message });
  }
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`Server running on http://localhost:${PORT}`));