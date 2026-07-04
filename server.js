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
const https = require('https');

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
let creds;
const credPathLocal = './amb-media-user-paid-e380bdbc6a6a.json';
const credPathLocal2 = './service-account.json';
const credPathGlobal = '../service-account.json';
const credPathAbsolute = '/app/applet/service-account.json';

if (fs.existsSync(credPathLocal)) {
  creds = JSON.parse(fs.readFileSync(credPathLocal, 'utf8'));
} else if (fs.existsSync(credPathLocal2)) {
  creds = JSON.parse(fs.readFileSync(credPathLocal2, 'utf8'));
} else if (fs.existsSync(credPathGlobal)) {
  creds = JSON.parse(fs.readFileSync(credPathGlobal, 'utf8'));
} else if (fs.existsSync(credPathAbsolute)) {
  creds = JSON.parse(fs.readFileSync(credPathAbsolute, 'utf8'));
} else {
  console.warn('WARNING: Credentials file not found, creating dummy object');
  creds = {};
}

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
        if (row[0] && row[1] !== undefined && row[1] !== null) {
          const key = String(row[0]).trim().toLowerCase();
          settings[key] = String(row[1]).trim();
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

// Test Telegram Bot Connection
app.post('/api/telegram/test', async (req, res) => {
  try {
    const { token, chatId } = req.body;
    if (!token || !chatId || token.trim() === '' || chatId.trim() === '') {
      return res.status(400).json({ success: false, message: 'Token Bot dan Chat ID wajib diisi' });
    }
    const message = `🤖 *AMB Media — Test Notification*\n\nHore! Koneksi Telegram Bot Anda berhasil dikonfigurasi dengan sukses.\n\n🕒 Waktu: ${new Date().toLocaleString('id-ID', { timeZone: 'Asia/Jakarta' })} WIB\n🟢 Status: AKTIF & SIAP`;
    const resBody = await sendTelegramMessage(token.trim(), chatId.trim(), message);
    res.json({ success: true, message: 'Pesan tes berhasil dikirim!', data: resBody });
  } catch (err) {
    res.status(500).json({ success: false, message: `Gagal mengirim pesan: ${err.message}` });
  }
});

// Fetch unique chats/groups from getUpdates
app.post('/api/telegram/get-chats', async (req, res) => {
  try {
    const { token } = req.body;
    if (!token || token.trim() === '') {
      return res.status(400).json({ success: false, message: 'Token Bot wajib diisi' });
    }
    
    const data = await getTelegramUpdates(token.trim());
    if (!data.ok) {
      return res.status(400).json({ success: false, message: data.description || 'Gagal mengambil updates dari Telegram. Pastikan token valid.' });
    }
    
    // Extract unique chats/groups
    const chats = [];
    const seenChatIds = new Set();
    
    if (data.result && Array.isArray(data.result)) {
      data.result.forEach(update => {
        let chat = null;
        if (update.message && update.message.chat) {
          chat = update.message.chat;
        } else if (update.my_chat_member && update.my_chat_member.chat) {
          chat = update.my_chat_member.chat;
        } else if (update.channel_post && update.channel_post.chat) {
          chat = update.channel_post.chat;
        }
        
        if (chat && chat.id && !seenChatIds.has(chat.id)) {
          seenChatIds.add(chat.id);
          chats.push({
            id: chat.id,
            title: chat.title || chat.username || `${chat.first_name || ''} ${chat.last_name || ''}`.trim() || 'Chat Tanpa Nama',
            type: chat.type || 'unknown'
          });
        }
      });
    }
    
    res.json({ success: true, chats });
  } catch (err) {
    res.status(500).json({ success: false, message: `Gagal mencari Chat ID: ${err.message}` });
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
    const { nama, email, wa, password, paket, amount, notes, voucherCode } = req.body;

    const sheets = await getAuth();
    const orderId = 'ORD-' + Date.now().toString().slice(-6);
    const timestamp = new Date().toISOString();

    // 1. Fetch settings to validate pricing and voucher
    const settingsResponse = await sheets.spreadsheets.values.get({
      spreadsheetId: CONFIG.orderSheetId,
      range: 'Settings!A1:C50'
    });

    const settings = {};
    if (settingsResponse.data.values) {
      settingsResponse.data.values.forEach(row => {
        if (row[0] && row[1]) {
          settings[row[0]] = row[1];
        }
      });
    }

    const weeklyPrice = parseInt(settings['weekly_price']) || 49000;
    const monthlyPrice = parseInt(settings['monthly_price']) || 149000;
    const basePrice = paket === 'weekly' ? weeklyPrice : monthlyPrice;

    let expectedAmount = basePrice;
    let voucherLog = '';

    // If voucher code is sent, validate it on the server
    if (voucherCode && voucherCode.trim()) {
      const vStatus = settings['voucher_status'] || 'off';
      const vCode = settings['voucher_code'] || '';
      const vDiscount = parseInt(settings['voucher_discount']) || 0;
      const vPackage = settings['voucher_package'] || 'all';

      if (vStatus !== 'on') {
        return res.status(400).json({ success: false, message: 'Fitur voucher sedang tidak aktif!' });
      }

      if (voucherCode.trim().toUpperCase() !== vCode.toUpperCase()) {
        return res.status(400).json({ success: false, message: 'Kode voucher tidak valid atau sudah kadaluarsa!' });
      }

      if (vPackage !== 'all' && vPackage !== paket) {
        return res.status(400).json({ success: false, message: `Voucher ini hanya berlaku untuk paket ${vPackage === 'weekly' ? 'Weekly' : 'Monthly'}!` });
      }

      // Calculate discounted price
      expectedAmount = basePrice - vDiscount;
      if (expectedAmount < 0) expectedAmount = 0;
      voucherLog = ` (Voucher: ${vCode} - Potongan Rp ${vDiscount.toLocaleString('id-ID')})`;
    }

    // Strict validation of the payment amount
    if (parseInt(amount) !== expectedAmount) {
      return res.status(400).json({ success: false, message: 'Jumlah pembayaran tidak sesuai dengan ketentuan!' });
    }

    await sheets.spreadsheets.values.append({
      spreadsheetId: CONFIG.orderSheetId,
      range: 'Orders!A:K',
      valueInputOption: 'RAW',
      resource: {
        values: [[orderId, timestamp, nama, email, wa, password, paket, amount, 'Pending', '', (notes || '') + voucherLog]]
      }
    });

    // Format and send Telegram Notification
    const formattedAmount = new Intl.NumberFormat('id-ID', { style: 'currency', currency: 'IDR', maximumFractionDigits: 0 }).format(amount);
    
    // Clean up WhatsApp number for wa.me link and display
    const rawWa = String(wa || '').replace(/\D/g, '');
    let cleanedWa = rawWa;
    if (cleanedWa.startsWith('0')) {
      cleanedWa = '62' + cleanedWa.slice(1);
    } else if (cleanedWa.length > 0 && !cleanedWa.startsWith('62')) {
      cleanedWa = '62' + cleanedWa;
    }
    const displayWa = cleanedWa ? '+' + cleanedWa : '-';

    const safeEscape = (str) => {
      if (str === undefined || str === null) return '';
      return String(str).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
    };

    const vText = voucherCode ? `🎟️ <b>Voucher:</b> <code>${safeEscape(voucherCode.trim().toUpperCase())}</code>${safeEscape(voucherLog)}\n` : '';

    const tgMsg = `🔔 <b>PESANAN BARU MASUK!</b> 🎉\n\n` +
                  `━━━━━━━━━━━━━━━━━━\n` +
                  `📦 <b>Order ID:</b> <code>${orderId}</code>\n` +
                  `👤 <b>Nama:</b> ${safeEscape(nama)}\n` +
                  `📧 <b>Email:</b> ${safeEscape(email)}\n` +
                  `📱 <b>WhatsApp:</b> ${safeEscape(displayWa)}\n` +
                  `🔗 <b>Link WA:</b> <a href="https://wa.me/${cleanedWa}">wa.me/${cleanedWa}</a>\n` +
                  `🏷️ <b>Paket:</b> ${paket === 'weekly' ? 'Weekly (Mingguan)' : 'Monthly (Bulanan)'}\n` +
                  vText +
                  `💰 <b>Total Bayar:</b> <b>${formattedAmount}</b>\n` +
                  `📝 <b>Catatan:</b> ${safeEscape(notes || '-')}\n` +
                  `━━━━━━━━━━━━━━━━━━\n` +
                  `⏳ <i>Silakan cek pembayaran di Google Sheets dan berikan aktivasi akun!</i>`;
    
    sendTelegramNotification(tgMsg).catch(err => {
      console.error('Telegram notification error:', err.message);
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

    const paymentDate = status === 'Lunas' ? new Date().toISOString() : '';

    await sheets.spreadsheets.values.update({
      spreadsheetId: CONFIG.orderSheetId,
      range: `Orders!I${rowIndex + 2}:J${rowIndex + 2}`,
      valueInputOption: 'RAW',
      resource: { values: [[status, paymentDate]] }
    });

    // Format and send Telegram update
    try {
      const order = orders[rowIndex];
      const nama = order['Nama'] || order['nama'] || '-';
      const email = order['Email'] || order['email'] || '-';
      const paket = order['Paket'] || order['paket'] || '-';
      
      const statusIcon = status.toLowerCase() === 'paid' ? '🟢' : '🔄';
      const tgMsg = `${statusIcon} <b>UPDATE STATUS ORDER!</b> 📦\n\n` +
                    `━━━━━━━━━━━━━━━━━━\n` +
                    `📦 <b>Order ID:</b> <code>${orderId}</code>\n` +
                    `👤 <b>Nama:</b> ${nama}\n` +
                    `📧 <b>Email:</b> ${email}\n` +
                    `🏷️ <b>Paket:</b> ${paket === 'weekly' ? 'Weekly (Mingguan)' : 'Monthly (Bulanan)'}\n` +
                    `🚦 <b>Status Baru:</b> <b>${status}</b>\n` +
                    `━━━━━━━━━━━━━━━━━━\n` +
                    `👤 <i>Diupdate via Admin Panel.</i>`;
                    
      sendTelegramNotification(tgMsg).catch(console.error);
    } catch (msgErr) {
      console.error('Error formatting status update telegram msg:', msgErr.message);
    }

    res.json({ success: true, message: 'Status berhasil diupdate' });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

app.delete('/api/orders/:orderId', async (req, res) => {
  try {
    const { orderId } = req.params;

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

    // Get spreadsheet info to find the sheetId for 'Orders'
    const spreadsheetInfo = await sheets.spreadsheets.get({
      spreadsheetId: CONFIG.orderSheetId
    });
    const sheet = spreadsheetInfo.data.sheets.find(s => s.properties.title === 'Orders');
    if (!sheet) {
      return res.status(404).json({ success: false, message: 'Sheet Orders tidak ditemukan' });
    }
    const sheetId = sheet.properties.sheetId;

    // Delete the row from the sheet ( rowIndex + 1 is the 0-based index of that row in sheet )
    await sheets.spreadsheets.batchUpdate({
      spreadsheetId: CONFIG.orderSheetId,
      resource: {
        requests: [
          {
            deleteDimension: {
              range: {
                sheetId: sheetId,
                dimension: 'ROWS',
                startIndex: rowIndex + 1,
                endIndex: rowIndex + 2
              }
            }
          }
        ]
      }
    });

    res.json({ success: true, message: 'Order berhasil dihapus' });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

app.put('/api/orders/:orderId', async (req, res) => {
  try {
    const { orderId } = req.params;
    const { nama, email, wa, password } = req.body;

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

    // Update Nama (C), Email (D), WhatsApp (E), Password (F)
    await sheets.spreadsheets.values.update({
      spreadsheetId: CONFIG.orderSheetId,
      range: `Orders!C${rowIndex + 2}:F${rowIndex + 2}`,
      valueInputOption: 'RAW',
      resource: {
        values: [[nama, email, wa, password]]
      }
    });

    res.json({ success: true, message: 'Data customer berhasil diupdate!' });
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
    const existingIndex = users.findIndex(u => u.username === email);

    if (existingIndex >= 0) {
      const existingUser = users[existingIndex];
      // If it is already fully completed (has userId and expiredAt), refuse
      if (existingUser.user_id && existingUser.expired_at) {
        return res.status(400).json({ success: false, message: 'User sudah ada dan aktif' });
      }

      // Otherwise, heal/complete the manual user row!
      const userId = 'usr_' + email.toLowerCase().replace(/[^a-z0-9]/g, '_') + '_' + Math.floor(Math.random() * 1000000);
      const createdAt = new Date().toISOString();
      const expiredAt = calculateExpired(paket);
      const passwordHash = crypto.createHash('sha256').update(password).digest('hex');
      const rowIndex = existingIndex + 2; // +2 because 1-based and 1 header row

      await sheets.spreadsheets.values.update({
        spreadsheetId: CONFIG.seedanceSheetId,
        range: `Sheet1!A${rowIndex}:H${rowIndex}`,
        valueInputOption: 'RAW',
        resource: {
          values: [[userId, email, passwordHash, 'user', existingUser.last_login || '', createdAt, expiredAt, existingUser.hwid || '']]
        }
      });

      return res.json({ success: true, userId, expiredAt, message: 'Akun manual berhasil dilengkapi!' });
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
  if (paket === 'forever') return 'forever';
  const days = PAKET_DAYS[paket] || 30;
  const date = new Date();
  date.setDate(date.getDate() + days);
  return date.toISOString();
}

// ============ TELEGRAM NOTIFICATION HELPERS ============
function sendTelegramMessage(token, chatId, message) {
  return new Promise((resolve, reject) => {
    const data = JSON.stringify({
      chat_id: chatId,
      text: message,
      parse_mode: 'HTML'
    });

    const options = {
      hostname: 'api.telegram.org',
      port: 443,
      path: `/bot${token}/sendMessage`,
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'Content-Length': Buffer.byteLength(data)
      }
    };

    const req = https.request(options, (res) => {
      let body = '';
      res.on('data', (chunk) => { body += chunk; });
      res.on('end', () => resolve(body));
    });

    req.on('error', (error) => reject(error));
    req.write(data);
    req.end();
  });
}

function getTelegramUpdates(token) {
  return new Promise((resolve, reject) => {
    const options = {
      hostname: 'api.telegram.org',
      port: 443,
      path: `/bot${token}/getUpdates`,
      method: 'GET'
    };

    const req = https.request(options, (res) => {
      let body = '';
      res.on('data', (chunk) => { body += chunk; });
      res.on('end', () => {
        try {
          resolve(JSON.parse(body));
        } catch (e) {
          resolve({ ok: false, error: 'Invalid JSON response' });
        }
      });
    });

    req.on('error', (error) => reject(error));
    req.end();
  });
}

async function sendTelegramNotification(message) {
  try {
    const sheets = await getAuth();
    const response = await sheets.spreadsheets.values.get({
      spreadsheetId: CONFIG.orderSheetId,
      range: 'Settings!A1:C50'
    });

    const settings = {};
    if (response.data.values) {
      response.data.values.forEach(row => {
        if (row[0] && row[1] !== undefined && row[1] !== null) {
          const key = String(row[0]).trim().toLowerCase();
          settings[key] = String(row[1]).trim();
        }
      });
    }

    const token = settings['telegram_bot_token'];
    const chatId = settings['telegram_chat_id'];

    if (token && chatId && token !== '' && chatId !== '') {
      console.log(`Sending Telegram notification... (Chat ID: ${chatId})`);
      const resBody = await sendTelegramMessage(token, chatId, message);
      console.log('✅ Telegram API response:', resBody);
    } else {
      console.log('⚠️ Telegram Bot Token or Chat ID not configured in Settings.');
    }
  } catch (err) {
    console.error('❌ Failed to send Telegram notification:', err.message);
  }
}

// ============ SERVER ============
const PORT = process.env.PORT || 3001;
app.listen(PORT, () => {
  console.log(`🚀 AMB Media Admin API running on port ${PORT}`);
  console.log(`📡 http://localhost:3001`);
});

// Export for testing
module.exports = app;