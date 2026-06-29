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
  adminEmail: 'admin@ambmedia.com',
  adminPassword: 'AMB2026!',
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
    if (hasPostBody) {
      try {
        body = JSON.parse(decodeURIComponent(hasPostBody));
        method = 'POST'; // Force as POST if postBody exists
        console.log('Parsed body from postBody:', JSON.stringify(body));
      } catch (parseErr) {
        console.log('postBody parse error:', parseErr);
        return htmlJsonResponse({ success: false, message: 'Invalid JSON in postBody' });
      }
    } else if (e.postData && e.postData.contents) {
      try {
        body = JSON.parse(e.postData.contents);
        console.log('Parsed body from postData:', JSON.stringify(body));
      } catch (parseErr) {
        console.log('postData parse error:', parseErr);
        return htmlJsonResponse({ success: false, message: 'Invalid JSON in postData' });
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
      case 'auth/login':
        result = adminLogin(body);
        break;
      case 'orders':
        result = Object.keys(body).length > 0 ? createOrder(body) : getOrders();
        break;
      case 'orders/update-status':
        result = updateOrderStatus(body);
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
      default:
        result = { success: false, message: 'Endpoint not found: ' + action };
    }

    // Check if callback is requested (for JSONP-like approach)
    const callback = e.parameter.callback;
    if (callback) {
      return ContentService
        .createTextOutput(`${callback}(${JSON.stringify(result)})`)
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }

    // Default: return JSON as HTML with postMessage (for cross-origin)
    return htmlJsonResponse(result);

  } catch(error) {
    return htmlJsonResponse({ success: false, message: error.toString() });
  }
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

function adminLogin(body) {
  const { email, password } = body;

  if (email === CONFIG.adminEmail && password === CONFIG.adminPassword) {
    return {
      success: true,
      token: Utilities.base64Encode(JSON.stringify({ email, loginAt: Date.now() })),
      admin: { email }
    };
  }

  return { success: false, message: 'Email atau password salah!' };
}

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

    // Check expired
    if (user.expired_at && user.expired_at !== 'forever') {
      const expiredDate = new Date(user.expired_at);
      if (expiredDate < new Date()) {
        return { success: false, message: 'Akun sudah expired!', expired: true };
      }
    }

    return {
      success: true,
      userId: user.user_id,
      email: user.username,
      expiredAt: user.expired_at,
      hwid: user.hwid
    };

  } catch(error) {
    return { success: false, message: error.toString() };
  }
}

// ============ SETTINGS ============

function getSettings() {
  try {
    // Cek cache dulu (cache 6 jam)
    const cache = CacheService.getScriptCache();
    const cached = cache.get('settings');
    if (cached) {
      console.log('getSettings: returning from cache');
      return { success: true, data: JSON.parse(cached) };
    }

    const ss = SpreadsheetApp.openById(CONFIG.orderSheetId);
    const sheet = ss.getSheetByName('Settings');

    if (!sheet) {
      return { success: true, data: {} };
    }

    const data = sheet.getDataRange().getValues();
    const settings = {};

    data.forEach(function(row) {
      if (row[0] && row[1]) {
        settings[row[0]] = row[1];
      }
    });

    // Simpan ke cache selama 6 jam
    cache.put('settings', JSON.stringify(settings), 21600);
    console.log('getSettings: fetched from sheet and cached');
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

    const data = sheet.getDataRange().getValues();
    const existingKeys = {};

    data.forEach(function(row, idx) {
      if (row[0]) existingKeys[row[0]] = idx + 1;
    });

    for (var key in settings) {
      if (existingKeys[key]) {
        sheet.getRange(existingKeys[key] + 1, 2).setValue(settings[key] || '');
      } else {
        sheet.appendRow([key, settings[key] || '']);
        existingKeys[key] = data.length;
      }
    }

    // Invalidate cache supaya getSettings ambil data fresh
    CacheService.getScriptCache().remove('settings');
    return { success: true, message: 'Settings saved' };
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

  const { nama, email, wa, password, paket, amount, notes } = body;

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

    sheet.appendRow([orderId, timestamp, nama, email, wa, password, paket, amount, statusBayar, tanggalBayar, notes || '']);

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

    if (statusColIndex >= 0) {
      sheet.getRange(rowIndex + 2, statusColIndex + 1).setValue(status);
    }

    return { success: true, message: 'Status berhasil diupdate' };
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

    if (users.some(function(u) { return u.username === email; })) {
      return { success: false, message: 'User sudah ada' };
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

    sheet.getRange(rowIndex + 2, 1, 1, 8).clearContent();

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