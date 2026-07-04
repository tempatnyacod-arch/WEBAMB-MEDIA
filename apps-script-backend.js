/**
 * AMB Media - Google Apps Script Backend
 * Mirror dari server.js untuk production deployment
 *
 * SETUP:
 * 1. Buka https://script.google.com
 * 2. Buat project baru
 * 3. Paste file ini (rename jadi Code.gs)
 * 4. Deploy > New Deployment > Web App
 * 5. Execute as: Me, Who has access: Anyone
 * 6. Copy URL deployment
 */

// Config - Spreadsheet IDs
const CONFIG = {
  orderSheetId: '1f3bC3KA2oZlLuHLOV56bWpyL3rjHezwcSa7Zjg-Qpko',
  seedanceSheetId: '11osPFpiSIlstTj45euOyx_Md5mL2V3RS_zHq-gHyXRs',
  orderSheetName: 'Orders',
  userSheetName: 'Sheet1'
};

const PAKET_DAYS = { weekly: 7, monthly: 30 };

// ============ HTTP HANDLERS ============

function doGet(e) {
  return handleRequest(e, 'GET');
}

function doPost(e) {
  return handleRequest(e, 'POST');
}

function handleRequest(e, method) {
  try {
    const action = e.parameter.action || '';

    // Debug - log all parameters
    console.log('handleRequest called');
    console.log('action:', action);
    console.log('method:', method);
    console.log('postBody param:', e.parameter.postBody ? 'exists' : 'missing');
    console.log('postData:', e.postData ? 'exists' : 'missing');

    // Parse body - support both POST body and URL param (for cross-origin)
    // If postBody is in URL params, treat as POST regardless of HTTP method
    let body = {};
    const hasPostBody = e.parameter.postBody;
    const callback = e.parameter.callback;

    if (hasPostBody) {
      try {
        body = JSON.parse(decodeURIComponent(hasPostBody));
        method = 'POST'; // Force as POST if postBody exists
        console.log('Parsed body from postBody:', JSON.stringify(body));
      } catch (parseErr) {
        console.log('postBody parse error:', parseErr);
        const errRes = { success: false, message: 'Invalid JSON in postBody' };
        if (callback) {
          return ContentService.createTextOutput(`${callback}(${JSON.stringify(errRes)})`).setMimeType(ContentService.MimeType.JAVASCRIPT);
        }
        return jsonResponse(errRes);
      }
    } else if (e.postData && e.postData.contents) {
      try {
        body = JSON.parse(e.postData.contents);
        console.log('Parsed body from postData:', JSON.stringify(body));
      } catch (parseErr) {
        console.log('postData parse error:', parseErr);
        const errRes = { success: false, message: 'Invalid JSON in postData' };
        if (callback) {
          return ContentService.createTextOutput(`${callback}(${JSON.stringify(errRes)})`).setMimeType(ContentService.MimeType.JAVASCRIPT);
        }
        return jsonResponse(errRes);
      }
    }

    let result;

    // Debug: log body state
    console.log('body before switch:', JSON.stringify(body));
    console.log('body keys:', Object.keys(body).length);

    switch(action) {
      case 'settings':
        result = getSettings();
        break;
      case 'settings/bulk':
        result = saveSettingsBulk(body);
        break;
      case 'orders':
        result = Object.keys(body).length > 0 ? createOrder(body) : getOrders();
        break;
      case 'orders/update-status':
        result = updateOrderStatus(body);
        break;
      case 'orders/update-customer':
        result = updateOrderCustomer(body);
        break;
      case 'users':
        result = Object.keys(body).length > 0 ? createUser(body) : getUsers();
        break;
      case 'user/login':
        result = userLogin(body);
        break;
      case 'users/extend-expired':
        result = extendUserExpired(body);
        break;
      case 'users/reset-hwid':
        result = resetUserHWID(body);
        break;
      case 'users/delete':
        result = deleteUser(body);
        break;
      case 'orders/delete':
        result = deleteOrder(body);
        break;
      default:
        result = { success: false, message: 'Endpoint not found: ' + action };
    }

    // Check if callback is requested (for JSONP-like approach)
    if (callback) {
      return ContentService
        .createTextOutput(`${callback}(${JSON.stringify(result)})`)
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }

    // Default: return standard JSON with CORS support (highly recommended)
    return jsonResponse(result);

  } catch(error) {
    const errRes = { success: false, message: error.toString() };
    const callback = (e && e.parameter) ? e.parameter.callback : null;
    if (callback) {
      return ContentService
        .createTextOutput(`${callback}(${JSON.stringify(errRes)})`)
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return jsonResponse(errRes);
  }
}

/**
 * Return JSON output directly with CORS headers
 */
function jsonResponse(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Return JSON wrapped in HTML (readable from iframe)
 */
function htmlJsonResponse(data) {
  const json = JSON.stringify(data);
  // Simple HTML with JSON in a data attribute and a script tag
  const html = '<!DOCTYPE html><html><head><meta charset="UTF-8"></head><body>' +
    '<div id="json-data" style="display:none">' + json.replace(/</g, '&lt;').replace(/>/g, '&gt;') + '</div>' +
    '<script>window.parent.postMessage({type:"appsResponse",data:' + json + '},"*")</script>' +
    '</body></html>';

  return HtmlService.createHtmlOutput(html)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Simple HTML response
 */
function htmlResponse(html) {
  return HtmlService.createHtmlOutput(html)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ============ AUTHENTICATION ============

function userLogin(body) {
  const { email, password } = body;

  if (!email || !password) {
    return { success: false, message: 'Email dan password wajib diisi' };
  }

  try {
    const ss = SpreadsheetApp.openById(CONFIG.seedanceSheetId);
    const sheet = ss.getSheetByName(CONFIG.userSheetName);
    const data = sheet.getDataRange().getValues();
    const users = parseData(data);

    const user = users.find(u => u.username === email);

    if (!user) {
      return { success: false, message: 'Akun tidak ditemukan!' };
    }

    // Verify password
    const passwordHash = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, password, Utilities.Charset.UTF_8)
      .map(function(b) { return ('0' + (b < 0 ? b + 256 : b).toString(16)).slice(-2); })
      .join('');

    const isHashedPassword = user.password_hash && user.password_hash.length === 64;
    let isValid = false;

    if (isHashedPassword) {
      isValid = user.password_hash === passwordHash;
    } else {
      isValid = user.password_hash === password;
    }

    if (!isValid) {
      return { success: false, message: 'Password salah!' };
    }

    // Check expired status (user tetap bisa login, tapi info expired dikirim ke frontend)
    let isExpired = false;
    if (user.expired_at && user.expired_at !== 'forever') {
      const expiredDate = new Date(user.expired_at);
      if (expiredDate < new Date()) {
        isExpired = true;
      }
    }

    return {
      success: true,
      userId: user.user_id,
      email: user.username,
      role: user.role || 'user',
      expiredAt: user.expired_at,
      expired: isExpired,
      hwid: user.hwid
    };

  } catch(error) {
    return { success: false, message: error.toString() };
  }
}

// ============ SETTINGS ============

function getSettings() {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.orderSheetId);
    const sheet = ss.getSheetByName('Settings');

    if (!sheet) {
      return { success: true, data: {} };
    }

    const data = sheet.getDataRange().getValues();
    const settings = {};

    data.forEach(function(row) {
      const key = row[0] ? String(row[0]).trim() : '';
      if (key && key.toLowerCase() !== 'key' && key.toLowerCase() !== 'setting key') {
        settings[key.toLowerCase()] = row[1] !== undefined && row[1] !== null ? String(row[1]).trim() : '';
      }
    });

    console.log('getSettings: fetched fresh from sheet');
    return { success: true, data: settings };
  } catch(error) {
    return { success: false, message: error.toString() };
  }
}

function saveSettingsBulk(body) {
  const { settings } = body;

  if (!settings || typeof settings !== 'object') {
    return { success: false, message: 'Settings object required' };
  }

  try {
    const ss = SpreadsheetApp.openById(CONFIG.orderSheetId);
    let sheet = ss.getSheetByName('Settings');

    if (!sheet) {
      sheet = ss.insertSheet('Settings');
    }

    // 1. Get existing settings to merge (prevent losing manually added keys)
    const data = sheet.getDataRange().getValues();
    const mergedSettings = {};

    data.forEach(function(row) {
      const key = row[0] ? String(row[0]).trim() : '';
      const val = row[1] !== undefined && row[1] !== null ? String(row[1]).trim() : '';
      if (key && key.toLowerCase() !== 'key' && key.toLowerCase() !== 'setting key') {
        mergedSettings[key] = val;
      }
    });

    // 2. Merge with the new settings from the payload
    for (var key in settings) {
      if (settings.hasOwnProperty(key)) {
        const cleanKey = String(key).trim();
        if (cleanKey) {
          mergedSettings[cleanKey] = String(settings[key] !== undefined && settings[key] !== null ? settings[key] : '').trim();
        }
      }
    }

    // 3. Completely clear the sheet so we remove duplicates/messy rows
    sheet.clear();

    // 4. Create nice clean headers
    sheet.getRange(1, 1, 1, 2).setValues([['Key', 'Value']]);
    sheet.getRange(1, 1, 1, 2).setFontWeight('bold').setBackground('#E2E8F0').setHorizontalAlignment('left');

    // 5. Write sorted key-value pairs
    const sortedKeys = Object.keys(mergedSettings).sort();
    const rowsToWrite = [];
    sortedKeys.forEach(function(k) {
      rowsToWrite.push([k, mergedSettings[k]]);
    });

    if (rowsToWrite.length > 0) {
      sheet.getRange(2, 1, rowsToWrite.length, 2).setValues(rowsToWrite);
      
      // Add subtle borders for clean spreadsheet appearance
      const range = sheet.getRange(1, 1, rowsToWrite.length + 1, 2);
      range.setBorder(true, true, true, true, true, true, '#CBD5E1', SpreadsheetApp.BorderStyle.SOLID);
    }

    // Auto fit columns
    sheet.autoResizeColumn(1);
    sheet.autoResizeColumn(2);

    // Invalidate cache supaya getSettings ambil data fresh
    CacheService.getScriptCache().remove('settings');
    return { success: true, message: 'Settings saved and sheet cleaned successfully' };
  } catch(error) {
    return { success: false, message: error.toString() };
  }
}

// ============ ORDERS ============

function getOrders() {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.orderSheetId);
    const sheet = ss.getSheetByName(CONFIG.orderSheetName);

    if (!sheet) {
      return { success: true, data: [] };
    }

    const data = sheet.getDataRange().getValues();
    const orders = parseData(data);
    return { success: true, data: orders };
  } catch(error) {
    return { success: false, message: error.toString() };
  }
}

function createOrder(body) {
  // Debug log
  console.log('createOrder called with body:', JSON.stringify(body));

  if (!body || typeof body !== 'object') {
    return { success: false, message: 'Invalid body: ' + JSON.stringify(body) };
  }

  const { nama, email, wa, password, paket, amount, notes, voucherCode } = body;

  try {
    const ss = SpreadsheetApp.openById(CONFIG.orderSheetId);
    const sheet = ss.getSheetByName(CONFIG.orderSheetName);

    if (!sheet) {
      return { success: false, message: 'Sheet Orders tidak ditemukan' };
    }

    const orderId = 'ORD-' + Date.now().toString().slice(-6);
    const timestamp = new Date().toISOString();
    const statusBayar = 'Pending';
    const tanggalBayar = '';

    // 1. Fetch settings to validate pricing and voucher
    const settingsObj = getSettings();
    const settings = settingsObj.success ? settingsObj.data : {};

    const weeklyPrice = parseInt(settings['weekly_price']) || 49000;
    const monthlyPrice = parseInt(settings['monthly_price']) || 149000;
    const basePrice = paket === 'weekly' ? weeklyPrice : monthlyPrice;

    let expectedAmount = basePrice;
    let voucherLog = '';

    // If voucher code is sent, validate it on the server
    if (voucherCode && String(voucherCode).trim()) {
      const vStatus = settings['voucher_status'] || 'off';
      const vCode = settings['voucher_code'] || '';
      const vDiscount = parseInt(settings['voucher_discount']) || 0;
      const vPackage = settings['voucher_package'] || 'all';

      if (vStatus !== 'on') {
        return { success: false, message: 'Fitur voucher sedang tidak aktif!' };
      }

      if (String(voucherCode).trim().toUpperCase() !== String(vCode).toUpperCase()) {
        return { success: false, message: 'Kode voucher tidak valid atau sudah kadaluarsa!' };
      }

      if (vPackage !== 'all' && vPackage !== paket) {
        return { success: false, message: 'Voucher ini hanya berlaku untuk paket ' + (vPackage === 'weekly' ? 'Weekly' : 'Monthly') + '!' };
      }

      // Calculate discounted price
      expectedAmount = basePrice - vDiscount;
      if (expectedAmount < 0) expectedAmount = 0;
      voucherLog = ' (Voucher: ' + vCode + ' - Potongan Rp ' + vDiscount.toLocaleString('id-ID') + ')';
    }

    // Strict validation of the payment amount
    if (parseInt(amount) !== expectedAmount) {
      return { success: false, message: 'Jumlah pembayaran tidak sesuai dengan ketentuan!' };
    }

    const finalNotes = (notes || '') + voucherLog;
    sheet.appendRow([orderId, timestamp, nama, email, wa, password, paket, amount, statusBayar, tanggalBayar, finalNotes]);

    // Send Telegram Notification
    try {
      // Format Amount
      const formattedAmount = 'Rp ' + Number(amount).toLocaleString('id-ID');

      // Clean up WhatsApp number for wa.me link and display
      const rawWa = String(wa || '').replace(/\D/g, '');
      let cleanedWa = rawWa;
      if (cleanedWa.indexOf('0') === 0) {
        cleanedWa = '62' + cleanedWa.slice(1);
      } else if (cleanedWa.length > 0 && cleanedWa.indexOf('62') !== 0) {
        cleanedWa = '62' + cleanedWa;
      }
      const displayWa = cleanedWa ? '+' + cleanedWa : '-';

      const safeEscape = function(str) {
        if (str === undefined || str === null) return '';
        return String(str).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
      };

      const vText = voucherCode ? '🎟️ <b>Voucher:</b> <code>' + safeEscape(String(voucherCode).trim().toUpperCase()) + '</code>' + safeEscape(voucherLog) + '\n' : '';

      const tgMsg = '🔔 <b>PESANAN BARU MASUK!</b> 🎉\n\n' +
                    '━━━━━━━━━━━━━━━━━━\n' +
                    '📦 <b>Order ID:</b> <code>' + orderId + '</code>\n' +
                    '👤 <b>Nama:</b> ' + safeEscape(nama) + '\n' +
                    '📧 <b>Email:</b> ' + safeEscape(email) + '\n' +
                    '📱 <b>WhatsApp:</b> ' + safeEscape(displayWa) + '\n' +
                    '🔗 <b>Link WA:</b> <a href="https://wa.me/' + cleanedWa + '">wa.me/' + cleanedWa + '</a>\n' +
                    '🏷️ <b>Paket:</b> ' + (paket === 'weekly' ? 'Weekly (Mingguan)' : 'Monthly (Bulanan)') + '\n' +
                    vText +
                    '💰 <b>Total Bayar:</b> <b>' + formattedAmount + '</b>\n' +
                    '📝 <b>Catatan:</b> ' + safeEscape(notes || '-') + '\n' +
                    '━━━━━━━━━━━━━━━━━━\n' +
                    '⏳ <i>Silakan cek pembayaran di Google Sheets dan berikan aktivasi akun!</i>';

      sendTelegramNotification(tgMsg);
    } catch (tgErr) {
      console.log('Error preparing order telegram notification: ' + tgErr.toString());
    }

    return { success: true, orderId: orderId };
  } catch(error) {
    return { success: false, message: error.toString() };
  }
}

function updateOrderStatus(body) {
  const { orderId, status } = body;

  try {
    const ss = SpreadsheetApp.openById(CONFIG.orderSheetId);
    const sheet = ss.getSheetByName(CONFIG.orderSheetName);
    const data = sheet.getDataRange().getValues();
    const orders = parseData(data);

    const rowIndex = orders.findIndex(function(o) { return o['Order ID'] === orderId; });

    if (rowIndex === -1) {
      return { success: false, message: 'Order tidak ditemukan' };
    }

    const headers = data[0];
    const statusColIndex = headers.indexOf('Status Bayar');
    const paymentDateColIndex = headers.indexOf('Tanggal Bayar');

    if (statusColIndex >= 0) {
      sheet.getRange(rowIndex + 2, statusColIndex + 1).setValue(status);
      const paymentDateVal = (status === 'Lunas') ? new Date().toISOString() : '';
      const finalPaymentDateColIndex = paymentDateColIndex >= 0 ? paymentDateColIndex : statusColIndex + 1;
      sheet.getRange(rowIndex + 2, finalPaymentDateColIndex + 1).setValue(paymentDateVal);
    }

    // Send Telegram Update
    try {
      const order = orders[rowIndex];
      const nama = order['Nama'] || order['nama'] || '-';
      const email = order['Email'] || order['email'] || '-';
      const paket = order['Paket'] || order['paket'] || '-';
      
      const statusIcon = (String(status).toLowerCase() === 'lunas' || String(status).toLowerCase() === 'paid') ? '🟢' : '🔄';
      const tgMsg = statusIcon + ' <b>UPDATE STATUS ORDER!</b> 📦\n\n' +
                    '━━━━━━━━━━━━━━━━━━\n' +
                    '📦 <b>Order ID:</b> <code>' + orderId + '</code>\n' +
                    '👤 <b>Nama:</b> ' + nama + '\n' +
                    '📧 <b>Email:</b> ' + email + '\n' +
                    '🏷️ <b>Paket:</b> ' + (paket === 'weekly' ? 'Weekly (Mingguan)' : 'Monthly (Bulanan)') + '\n' +
                    '🚦 <b>Status Baru:</b> <b>' + status + '</b>\n' +
                    '━━━━━━━━━━━━━━━━━━\n' +
                    '👤 <i>Diupdate via Admin Panel.</i>';
                    
      sendTelegramNotification(tgMsg);
    } catch (tgErr) {
      console.log('Error preparing status update telegram notification: ' + tgErr.toString());
    }

    return { success: true, message: 'Status berhasil diupdate' };
  } catch(error) {
    return { success: false, message: error.toString() };
  }
}

function sendTelegramNotification(message) {
  try {
    console.log('Starting sendTelegramNotification...');
    const settingsObj = getSettings();
    if (!settingsObj || !settingsObj.success || !settingsObj.data) {
      console.log('❌ Failed to fetch settings for Telegram notification. Response: ' + JSON.stringify(settingsObj));
      return;
    }
    const settings = settingsObj.data;
    const token = settings['telegram_bot_token'];
    const chatId = settings['telegram_chat_id'];

    console.log('DEBUG GAS Settings keys found: ' + Object.keys(settings).join(', '));
    console.log('DEBUG GAS Token length: ' + (token ? token.length : 0) + ', Chat ID length: ' + (chatId ? chatId.length : 0));

    if (token && chatId && String(token).trim() !== '' && String(chatId).trim() !== '') {
      const trimmedToken = String(token).trim();
      const trimmedChatId = String(chatId).trim();
      console.log('Sending Telegram notification via GAS (Chat ID: ' + trimmedChatId + ')...');
      const url = 'https://api.telegram.org/bot' + trimmedToken + '/sendMessage';
      const payload = {
        chat_id: trimmedChatId,
        text: message,
        parse_mode: 'HTML'
      };
      const options = {
        method: 'post',
        contentType: 'application/json',
        payload: JSON.stringify(payload),
        muteHttpExceptions: true
      };
      const response = UrlFetchApp.fetch(url, options);
      console.log('✅ GAS Telegram API response: ' + response.getContentText());
    } else {
      console.log('⚠️ Telegram Bot Token or Chat ID not configured in Settings. (Keys: ' + Object.keys(settings).join(', ') + ')');
    }
  } catch (err) {
    console.log('❌ Failed to send Telegram notification in GAS: ' + err.toString());
  }
}

function updateOrderCustomer(body) {
  const { orderId, nama, email, wa, password } = body;

  try {
    const ss = SpreadsheetApp.openById(CONFIG.orderSheetId);
    const sheet = ss.getSheetByName(CONFIG.orderSheetName);
    const data = sheet.getDataRange().getValues();
    const orders = parseData(data);

    const rowIndex = orders.findIndex(function(o) { return o['Order ID'] === orderId; });

    if (rowIndex === -1) {
      return { success: false, message: 'Order tidak ditemukan' };
    }

    const headers = data[0];
    const namaColIndex = headers.indexOf('Nama');
    const emailColIndex = headers.indexOf('Email');
    const waColIndex = headers.indexOf('WhatsApp');
    const passColIndex = headers.indexOf('Password App');

    if (namaColIndex >= 0) sheet.getRange(rowIndex + 2, namaColIndex + 1).setValue(nama);
    if (emailColIndex >= 0) sheet.getRange(rowIndex + 2, emailColIndex + 1).setValue(email);
    if (waColIndex >= 0) sheet.getRange(rowIndex + 2, waColIndex + 1).setValue(wa);
    // Support either header name
    const passIndex = passColIndex >= 0 ? passColIndex : headers.indexOf('password');
    if (passIndex >= 0) sheet.getRange(rowIndex + 2, passIndex + 1).setValue(password);

    return { success: true, message: 'Data customer berhasil diupdate!' };
  } catch(error) {
    return { success: false, message: error.toString() };
  }
}

function deleteOrder(body) {
  const { orderId } = body;

  try {
    const ss = SpreadsheetApp.openById(CONFIG.orderSheetId);
    const sheet = ss.getSheetByName(CONFIG.orderSheetName);
    const data = sheet.getDataRange().getValues();
    const orders = parseData(data);

    const rowIndex = orders.findIndex(function(o) { return o['Order ID'] === orderId; });

    if (rowIndex === -1) {
      return { success: false, message: 'Order tidak ditemukan' };
    }

    // Delete the row (rowIndex + 2 since index is 0-based and 1st row is header)
    sheet.deleteRow(rowIndex + 2);

    return { success: true, message: 'Order berhasil dihapus' };
  } catch(error) {
    return { success: false, message: error.toString() };
  }
}

// ============ USERS ============

function getUsers() {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.seedanceSheetId);
    const sheet = ss.getSheetByName(CONFIG.userSheetName);

    if (!sheet) {
      return { success: true, data: [] };
    }

    const data = sheet.getDataRange().getValues();
    const users = parseData(data);
    return { success: true, data: users };
  } catch(error) {
    return { success: false, message: error.toString() };
  }
}

function createUser(body) {
  const { email, password, paket } = body;

  try {
    const ss = SpreadsheetApp.openById(CONFIG.seedanceSheetId);
    const sheet = ss.getSheetByName(CONFIG.userSheetName);
    const data = sheet.getDataRange().getValues();
    const users = parseData(data);

    const existingIndex = users.findIndex(function(u) { return u.username === email; });

    if (existingIndex >= 0) {
      const existingUser = users[existingIndex];
      // If already fully completed, refuse
      if (existingUser.user_id && existingUser.expired_at) {
        return { success: false, message: 'User sudah ada dan aktif' };
      }

      // Heal/complete the manual user row!
      const userId = 'usr_' + email.toLowerCase().replace(/[^a-z0-9]/g, '_') + '_' + Math.floor(Math.random() * 1000000);
      const createdAt = new Date().toISOString();
      const expiredAt = calculateExpired(paket);
      const passwordHash = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, password, Utilities.Charset.UTF_8)
        .map(function(b) { return ('0' + (b < 0 ? b + 256 : b).toString(16)).slice(-2); })
        .join('');
      const rowIndex = existingIndex + 2; // +2 because 1-based and 1 header row

      sheet.getRange(rowIndex, 1, 1, 8).setValues([[
        userId,
        email,
        passwordHash,
        'user',
        existingUser.last_login || '',
        createdAt,
        expiredAt,
        existingUser.hwid || ''
      ]]);

      return { success: true, userId: userId, expiredAt: expiredAt, message: 'Akun manual berhasil dilengkapi!' };
    }

    const userId = 'usr_' + email.toLowerCase().replace(/[^a-z0-9]/g, '_') + '_' + Math.floor(Math.random() * 1000000);
    const createdAt = new Date().toISOString();
    const expiredAt = calculateExpired(paket);
    const passwordHash = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, password, Utilities.Charset.UTF_8)
      .map(function(b) { return ('0' + (b < 0 ? b + 256 : b).toString(16)).slice(-2); })
      .join('');

    sheet.appendRow([userId, email, passwordHash, 'user', '', createdAt, expiredAt, '']);

    return { success: true, userId, expiredAt };
  } catch(error) {
    return { success: false, message: error.toString() };
  }
}

function extendUserExpired(body) {
  const { userId, days } = body;

  try {
    const ss = SpreadsheetApp.openById(CONFIG.seedanceSheetId);
    const sheet = ss.getSheetByName(CONFIG.userSheetName);
    const data = sheet.getDataRange().getValues();
    const users = parseData(data);

    const rowIndex = users.findIndex(function(u) { return u.user_id === userId; });

    if (rowIndex === -1) {
      return { success: false, message: 'User tidak ditemukan' };
    }

    const user = users[rowIndex];
    let newExpired;

    if (user.expired_at === 'forever') {
      newExpired = new Date();
    } else {
      newExpired = new Date(user.expired_at);
    }

    newExpired.setDate(newExpired.getDate() + parseInt(days));
    sheet.getRange(rowIndex + 2, 7).setValue(newExpired.toISOString());

    return { success: true, expiredAt: newExpired.toISOString() };
  } catch(error) {
    return { success: false, message: error.toString() };
  }
}

function resetUserHWID(body) {
  const { userId } = body;

  try {
    const ss = SpreadsheetApp.openById(CONFIG.seedanceSheetId);
    const sheet = ss.getSheetByName(CONFIG.userSheetName);
    const data = sheet.getDataRange().getValues();
    const users = parseData(data);

    const rowIndex = users.findIndex(function(u) { return u.user_id === userId; });

    if (rowIndex === -1) {
      return { success: false, message: 'User tidak ditemukan' };
    }

    sheet.getRange(rowIndex + 2, 8).setValue('');

    return { success: true, message: 'HWID berhasil di-reset' };
  } catch(error) {
    return { success: false, message: error.toString() };
  }
}

function deleteUser(body) {
  const { userId } = body;

  try {
    const ss = SpreadsheetApp.openById(CONFIG.seedanceSheetId);
    const sheet = ss.getSheetByName(CONFIG.userSheetName);
    const data = sheet.getDataRange().getValues();
    const users = parseData(data);

    const rowIndex = users.findIndex(function(u) { return u.user_id === userId; });

    if (rowIndex === -1) {
      return { success: false, message: 'User tidak ditemukan' };
    }

    sheet.deleteRow(rowIndex + 2);

    return { success: true, message: 'User berhasil dihapus' };
  } catch(error) {
    return { success: false, message: error.toString() };
  }
}

// ============ UTILITIES ============

function parseData(data) {
  if (!data || data.length < 2) return [];

  const headers = data[0];
  return data.slice(1).map(function(row) {
    const obj = {};
    headers.forEach(function(h, i) {
      obj[h] = row[i] || '';
    });
    return obj;
  }).filter(function(obj) {
    // Filter out completely empty or blank rows
    var hasValue = false;
    for (var key in obj) {
      if (obj.hasOwnProperty(key)) {
        var val = obj[key];
        if (val !== undefined && val !== null && String(val).trim() !== '') {
          // If the key is 'role' or 'status' or similar and the rest are empty, we might still treat it as empty.
          // But usually, an empty row has ALL values empty or only default empty string values.
          // Let's check if the main unique identifier like 'user_id', 'username', 'Order ID', 'Email', or 'Nama' is filled.
          if (key === 'user_id' || key === 'username' || key === 'Order ID' || key === 'Customer Name' || key === 'Email') {
            hasValue = true;
            break;
          }
          // If none of those primary keys exist in headers, any non-empty column qualifies
          hasValue = true;
        }
      }
    }
    return hasValue;
  });
}

function calculateExpired(paket) {
  const days = PAKET_DAYS[paket] || 30;
  const date = new Date();
  date.setDate(date.getDate() + days);
  return date.toISOString();
}

// ============ TEST FUNCTION ============

function testAPI() {
  const result = getSettings();
  Logger.log(JSON.stringify(result, null, 2));
}

function testKirimTelegram() {
  const msg = "<b>TEST NOTIFIKASI GAS</b> 🎉\n\n" +
              "━━━━━━━━━━━━━━━━━━\n" +
              "Pesan uji coba berhasil dikirim dari Google Apps Script Editor!\n" +
              "Status izin: ✅ OK";
  sendTelegramNotification(msg);
}