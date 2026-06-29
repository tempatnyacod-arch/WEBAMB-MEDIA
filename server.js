/**
 * AMB Media - Admin API Server
 * Backend proxy untuk Google Sheets API
 */

const express = require('express');
const cors = require('cors');
const { google } = require('googleapis');
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

const app = express();
app.use(cors());
app.use(express.json());

// Serve static files
app.use(express.static('.'));

// Serve index.html at root
app.get('/', (req, res) => {
  res.sendFile(path.join(__dirname, 'index.html'));
});

// Load credentials
const creds = JSON.parse(fs.readFileSync('./amb-media-user-paid-e380bdbc6a6a.json', 'utf8'));

// Config
const CONFIG = {
  orderSheetId: '1f3bC3KA2oZlLuHLOV56bWpyL3rjHezwcSa7Zjg-Qpko',
  seedanceSheetId: '11osPFpiSIlstTj45euOyx_Md5mL2V3RS_zHq-gHyXRs',
  adminEmail: 'admin@ambmedia.com',
  adminPassword: 'AMB2026!'
};

// Paket config
const PAKET_DAYS = { weekly: 7, monthly: 30 };

// ============ SETTINGS API ============
// Get settings from Settings sheet
app.get('/api/settings', async (req, res) => {
  try {
    const sheets = await getAuth();
    const response = await sheets.spreadsheets.values.get({
      spreadsheetId: CONFIG.orderSheetId,
      range: 'Settings!A1:C50'
    });

    const settings = {};
    if (response.data.values) {
      response.data.values.forEach(row => {
        if (row[0] && row[1]) {
          settings[row[0]] = row[1];
        }
      });
    }

    res.json({ success: true, data: settings });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

// Save settings to Settings sheet
app.post('/api/settings', async (req, res) => {
  try {
    const { key, value } = req.body;

    if (!key) {
      return res.status(400).json({ success: false, message: 'Key wajib diisi' });
    }

    const sheets = await getAuth();

    // Check if key exists
    const response = await sheets.spreadsheets.values.get({
      spreadsheetId: CONFIG.orderSheetId,
      range: 'Settings!A1:A50'
    });

    let rowIndex = -1;
    if (response.data.values) {
      rowIndex = response.data.values.findIndex(row => row[0] === key);
    }

    if (rowIndex >= 0) {
      // Update existing
      await sheets.spreadsheets.values.update({
        spreadsheetId: CONFIG.orderSheetId,
        range: `Settings!B${rowIndex + 1}`,
        valueInputOption: 'RAW',
        resource: { values: [[value]] }
      });
    } else {
      // Append new
      await sheets.spreadsheets.values.append({
        spreadsheetId: CONFIG.orderSheetId,
        range: 'Settings!A1:B50',
        valueInputOption: 'RAW',
        resource: { values: [[key, value]] }
      });
    }

    res.json({ success: true, message: 'Setting saved' });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

// Save multiple settings at once
app.post('/api/settings/bulk', async (req, res) => {
  try {
    const { settings } = req.body;

    if (!settings || typeof settings !== 'object') {
      return res.status(400).json({ success: false, message: 'Settings object required' });
    }

    const sheets = await getAuth();

    // Get existing keys
    const response = await sheets.spreadsheets.values.get({
      spreadsheetId: CONFIG.orderSheetId,
      range: 'Settings!A1:A50'
    });

    const existingKeys = {};
    if (response.data.values) {
      response.data.values.forEach((row, idx) => {
        if (row[0]) existingKeys[row[0]] = idx + 1;
      });
    }

    // Update or append each setting
    for (const [key, value] of Object.entries(settings)) {
      if (existingKeys[key]) {
        // Update existing row
        await sheets.spreadsheets.values.update({
          spreadsheetId: CONFIG.orderSheetId,
          range: `Settings!B${existingKeys[key]}`,
          valueInputOption: 'RAW',
          resource: { values: [[value || '']] }
        });
      } else {
        // Append new row
        await sheets.spreadsheets.values.append({
          spreadsheetId: CONFIG.orderSheetId,
          range: 'Settings!A1:B50',
          valueInputOption: 'RAW',
          resource: { values: [[key, value || '']] }
        });
        existingKeys[key] = Object.keys(existingKeys).length + 1;
      }
    }

    res.json({ success: true, message: 'Settings saved' });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

// Initialize Google Auth
async function getAuth() {
  const auth = new google.auth.GoogleAuth({
    credentials: creds,
    scopes: ['https://www.googleapis.com/auth/spreadsheets']
  });
  return google.sheets({ version: 'v4', auth });
}

// ============ AUTH ============
app.post('/api/auth/login', (req, res) => {
  const { email, password } = req.body;

  if (email === CONFIG.adminEmail && password === CONFIG.adminPassword) {
    res.json({
      success: true,
      token: btoa(JSON.stringify({ email, loginAt: Date.now() })),
      admin: { email }
    });
  } else {
    res.status(401).json({ success: false, message: 'Email atau password salah!' });
  }
});

// ============ ORDERS API ============
app.get('/api/orders', async (req, res) => {
  try {
    const sheets = await getAuth();
    const response = await sheets.spreadsheets.values.get({
      spreadsheetId: CONFIG.orderSheetId,
      range: 'Orders!A:K'
    });

    const orders = parseData(response.data.values);
    res.json({ success: true, data: orders });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

app.post('/api/orders', async (req, res) => {
  try {
    const { nama, email, wa, password, paket, amount, notes } = req.body;

    const sheets = await getAuth();
    const orderId = 'ORD-' + Date.now().toString().slice(-6);
    const timestamp = new Date().toISOString();

    await sheets.spreadsheets.values.append({
      spreadsheetId: CONFIG.orderSheetId,
      range: 'Orders!A:K',
      valueInputOption: 'RAW',
      resource: {
        values: [[orderId, timestamp, nama, email, wa, password, paket, amount, 'Pending', '', notes || '']]
      }
    });

    res.json({ success: true, orderId });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

app.put('/api/orders/:orderId/status', async (req, res) => {
  try {
    const { orderId } = req.params;
    const { status } = req.body;

    const sheets = await getAuth();
    const response = await sheets.spreadsheets.values.get({
      spreadsheetId: CONFIG.orderSheetId,
      range: 'Orders!A:K'
    });

    const orders = parseData(response.data.values);
    const rowIndex = orders.findIndex(o => o['Order ID'] === orderId);

    if (rowIndex === -1) {
      return res.status(404).json({ success: false, message: 'Order tidak ditemukan' });
    }

    await sheets.spreadsheets.values.update({
      spreadsheetId: CONFIG.orderSheetId,
      range: `Orders!J${rowIndex + 2}`,
      valueInputOption: 'RAW',
      resource: { values: [[status]] }
    });

    res.json({ success: true, message: 'Status berhasil diupdate' });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

// ============ USERS API ============
app.get('/api/users', async (req, res) => {
  try {
    const sheets = await getAuth();
    const response = await sheets.spreadsheets.values.get({
      spreadsheetId: CONFIG.seedanceSheetId,
      range: 'Sheet1!A:H'
    });

    const users = parseData(response.data.values);
    res.json({ success: true, data: users });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

app.post('/api/users', async (req, res) => {
  try {
    const { email, password, paket } = req.body;

    // Check if user exists
    const sheets = await getAuth();
    const response = await sheets.spreadsheets.values.get({
      spreadsheetId: CONFIG.seedanceSheetId,
      range: 'Sheet1!A:H'
    });

    const users = parseData(response.data.values);
    if (users.some(u => u.username === email)) {
      return res.status(400).json({ success: false, message: 'User sudah ada' });
    }

    // Create user
    const userId = 'usr_' + email.toLowerCase().replace(/[^a-z0-9]/g, '_') + '_' + Math.floor(Math.random() * 1000000);
    const createdAt = new Date().toISOString();
    const expiredAt = calculateExpired(paket);
    const passwordHash = crypto.createHash('sha256').update(password).digest('hex');

    await sheets.spreadsheets.values.append({
      spreadsheetId: CONFIG.seedanceSheetId,
      range: 'Sheet1!A:H',
      valueInputOption: 'RAW',
      resource: {
        values: [[userId, email, passwordHash, 'user', '', createdAt, expiredAt, '']]
      }
    });

    res.json({ success: true, userId, expiredAt });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

// ============ USER LOGIN API ============
// Development mode - accept plain text passwords and auto-hash
const DEV_MODE = true;

app.post('/api/user/login', async (req, res) => {
  try {
    const { email, password } = req.body;

    if (!email || !password) {
      return res.status(400).json({ success: false, message: 'Email dan password wajib diisi' });
    }

    const sheets = await getAuth();
    const response = await sheets.spreadsheets.values.get({
      spreadsheetId: CONFIG.seedanceSheetId,
      range: 'Sheet1!A:H'
    });

    const users = parseData(response.data.values);
    const user = users.find(u => u.username === email);

    if (!user) {
      return res.status(404).json({ success: false, message: 'Akun tidak ditemukan!' });
    }

    // Verify password
    const passwordHash = crypto.createHash('sha256').update(password).digest('hex');
    const isHashedPassword = user.password_hash && user.password_hash.length === 64;
    let isValid = false;

    if (isHashedPassword) {
      // Password already hashed - compare hashes
      isValid = user.password_hash === passwordHash;
    } else if (DEV_MODE) {
      // Development mode - accept plain text and auto-hash
      isValid = user.password_hash === password;

      // Auto-hash and update if valid and still plain text
      if (isValid && user.password_hash && user.password_hash.length < 64) {
        const rowIndex = users.findIndex(u => u.username === email);
        await sheets.spreadsheets.values.update({
          spreadsheetId: CONFIG.seedanceSheetId,
          range: `Sheet1!C${rowIndex + 2}`,
          valueInputOption: 'RAW',
          resource: { values: [[passwordHash]] }
        });
        console.log(`✅ Auto-hashed password for ${email}`);
      }
    }

    if (!isValid) {
      return res.status(401).json({ success: false, message: 'Password salah!' });
    }

    // Check expired
    if (user.expired_at && user.expired_at !== 'forever') {
      const expiredDate = new Date(user.expired_at);
      if (expiredDate < new Date()) {
        return res.status(403).json({ success: false, message: 'Akun sudah expired!', expired: true });
      }
    }

    // Update last login
    const rowIndex = users.findIndex(u => u.username === email);
    await sheets.spreadsheets.values.update({
      spreadsheetId: CONFIG.seedanceSheetId,
      range: `Sheet1!E${rowIndex + 2}`,
      valueInputOption: 'RAW',
      resource: { values: [[new Date().toISOString()]] }
    });

    res.json({
      success: true,
      userId: user.user_id,
      email: user.username,
      expiredAt: user.expired_at,
      hwid: user.hwid
    });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

app.put('/api/users/:userId/expired', async (req, res) => {
  try {
    const { userId } = req.params;
    const { days } = req.body;

    const sheets = await getAuth();
    const response = await sheets.spreadsheets.values.get({
      spreadsheetId: CONFIG.seedanceSheetId,
      range: 'Sheet1!A:H'
    });

    const users = parseData(response.data.values);
    const rowIndex = users.findIndex(u => u.user_id === userId);

    if (rowIndex === -1) {
      return res.status(404).json({ success: false, message: 'User tidak ditemukan' });
    }

    const user = users[rowIndex];
    let newExpired;
    if (user.expired_at === 'forever') {
      newExpired = new Date();
    } else {
      newExpired = new Date(user.expired_at);
    }
    newExpired.setDate(newExpired.getDate() + parseInt(days));

    await sheets.spreadsheets.values.update({
      spreadsheetId: CONFIG.seedanceSheetId,
      range: `Sheet1!G${rowIndex + 2}`,
      valueInputOption: 'RAW',
      resource: { values: [[newExpired.toISOString()]] }
    });

    res.json({ success: true, expiredAt: newExpired.toISOString() });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

app.put('/api/users/:userId/reset-hwid', async (req, res) => {
  try {
    const { userId } = req.params;

    const sheets = await getAuth();
    const response = await sheets.spreadsheets.values.get({
      spreadsheetId: CONFIG.seedanceSheetId,
      range: 'Sheet1!A:H'
    });

    const users = parseData(response.data.values);
    const rowIndex = users.findIndex(u => u.user_id === userId);

    if (rowIndex === -1) {
      return res.status(404).json({ success: false, message: 'User tidak ditemukan' });
    }

    await sheets.spreadsheets.values.update({
      spreadsheetId: CONFIG.seedanceSheetId,
      range: `Sheet1!H${rowIndex + 2}`,
      valueInputOption: 'RAW',
      resource: { values: [['']] }
    });

    res.json({ success: true, message: 'HWID berhasil di-reset' });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

app.delete('/api/users/:userId', async (req, res) => {
  try {
    const { userId } = req.params;

    const sheets = await getAuth();
    const response = await sheets.spreadsheets.values.get({
      spreadsheetId: CONFIG.seedanceSheetId,
      range: 'Sheet1!A:H'
    });

    const users = parseData(response.data.values);
    const rowIndex = users.findIndex(u => u.user_id === userId);

    if (rowIndex === -1) {
      return res.status(404).json({ success: false, message: 'User tidak ditemukan' });
    }

    // Clear row data
    await sheets.spreadsheets.values.update({
      spreadsheetId: CONFIG.seedanceSheetId,
      range: `Sheet1!A${rowIndex + 2}:H${rowIndex + 2}`,
      valueInputOption: 'RAW',
      resource: { values: [['', '', '', '', '', '', '', '']] }
    });

    res.json({ success: true, message: 'User berhasil dihapus' });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

// ============ UTILS ============
function parseData(rows) {
  if (!rows || rows.length < 2) return [];
  const headers = rows[0];
  return rows.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = row[i] || '');
    return obj;
  });
}

function calculateExpired(paket) {
  const days = PAKET_DAYS[paket] || 30;
  const date = new Date();
  date.setDate(date.getDate() + days);
  return date.toISOString();
}

// ============ SERVER ============
const PORT = process.env.PORT || 3001;
app.listen(PORT, () => {
  console.log(`🚀 AMB Media Admin API running on port ${PORT}`);
  console.log(`📡 http://localhost:3001`);
});

// Export for testing
module.exports = app;