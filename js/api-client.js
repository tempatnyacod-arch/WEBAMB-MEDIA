/**
 * AMB Media - API Client
 * Facilitates communication between the frontend HTML files and the backend REST API
 */

var APPS_SCRIPT_URL = 'https://script.google.com/macros/s/AKfycbztb09CYgSOilRpw3W2xX9re4zPVna57GUcMyVIlRnCC3CwZLFJ8fZr9EWjQmD6QdYt/exec';

function getApiBase() {
  const storedUrl = localStorage.getItem('API_URL') || localStorage.getItem('amb_api_server_url');
  if (storedUrl) return storedUrl;
  
  const host = window.location.hostname;
  if (host.includes('.web.app') || host.includes('.firebaseapp.com')) {
    return APPS_SCRIPT_URL;
  }
  return window.location.origin;
}

var BASE_URL = getApiBase();
var PREFIX = (!BASE_URL.includes('script.google.com') && window.location.pathname.startsWith('/ambmedia-web')) ? '/ambmedia-web' : '';
var isAppsScript = BASE_URL.includes('script.google.com');

var api = {
  // Helper to make fetch requests
  async request(path, options = {}) {
    if (isAppsScript) {
      return this.requestAppsScript(path, options);
    }

    const url = `${BASE_URL}${PREFIX}${path}`;
    console.log(`[API Client] Pathname: "${window.location.pathname}", Prefix: "${PREFIX}", Requesting URL: "${url}"`);
    const token = localStorage.getItem('amb_token');

    const headers = {
      'Content-Type': 'application/json',
      ...(token ? { 'Authorization': `Bearer ${token}` } : {}),
      ...options.headers
    };

    try {
      const response = await fetch(url, {
        ...options,
        headers
      });

      if (!response.ok) {
        const errData = await response.json().catch(() => ({}));
        throw new Error(errData.message || `HTTP error! status: ${response.status}`);
      }

      return await response.json();
    } catch (error) {
      console.error(`API Error on ${path}:`, error);
      return { success: false, message: error.message };
    }
  },

  // Helper to make requests to Google Apps Script (Standard CORS fetch first, JSONP fallback)
  async requestAppsScript(path, options = {}) {
    // Parse body if any
    let body = {};
    if (options.body) {
      try {
        body = JSON.parse(options.body);
      } catch (e) {
        body = {};
      }
    }

    // Map paths to Apps Script action parameter and body format
    let action = '';
    let finalBody = { ...body };

    if (path === '/api/auth/login') {
      action = 'auth/login';
    } else if (path === '/api/orders') {
      action = 'orders';
    } else if (path.startsWith('/api/orders/') && path.endsWith('/status')) {
      action = 'orders/update-status';
      const orderId = path.split('/')[3];
      finalBody.orderId = orderId;
    } else if (path.startsWith('/api/orders/')) {
      const orderId = path.split('/')[3];
      finalBody.orderId = orderId;
      if (options.method === 'DELETE') {
        action = 'orders/delete';
      } else {
        action = 'orders/update-customer';
      }
    } else if (path === '/api/users') {
      action = 'users';
    } else if (path.startsWith('/api/users/') && path.endsWith('/expired')) {
      action = 'users/extend-expired';
      const userId = path.split('/')[3];
      finalBody.userId = userId;
    } else if (path.startsWith('/api/users/') && path.endsWith('/reset-hwid')) {
      action = 'users/reset-hwid';
      const userId = path.split('/')[3];
      finalBody.userId = userId;
    } else if (path.startsWith('/api/users/')) {
      action = 'users/delete';
      const userId = path.split('/')[3];
      finalBody.userId = userId;
    } else if (path === '/api/settings') {
      action = 'settings';
    } else if (path === '/api/settings/bulk') {
      action = 'settings/bulk';
    } else if (path === '/api/user/login') {
      action = 'user/login';
    } else {
      action = path.replace(/^\/api\//, '');
    }

    console.log(`[API Client GAS] Routing: "${path}" -> Action: "${action}"`, finalBody);

    try {
      const url = `${BASE_URL}?action=${action}`;

      // To prevent CORS preflight OPTIONS requests, we use text/plain.
      // Google Apps Script accepts and parses this from e.postData.contents perfectly.
      const response = await fetch(url, {
        method: 'POST',
        credentials: 'omit',
        headers: {
          'Content-Type': 'text/plain;charset=utf-8'
        },
        body: JSON.stringify(finalBody)
      });

      if (!response.ok) {
        throw new Error(`HTTP Error: ${response.status}`);
      }

      const resText = await response.text();
      try {
        return JSON.parse(resText);
      } catch (err) {
        console.warn('[API Client GAS] Response is not valid JSON, trying to fallback:', resText);
        if (resText.includes('DOCTYPE html') || resText.includes('<html')) {
          return { success: false, message: 'Google Apps Script returned an HTML page. Make sure you deployed as Web App with Access: Anyone.' };
        }
        return { success: false, message: 'Response format error from GAS: ' + resText };
      }
    } catch (fetchErr) {
      console.error('[API Client GAS] Fetch failed, trying JSONP fallback...', fetchErr);
      
      return new Promise((resolve) => {
        const callbackName = 'gas_callback_' + Date.now() + '_' + Math.floor(Math.random() * 100000);
        let timeoutId;

        // Handle the response
        window[callbackName] = (response) => {
          clearTimeout(timeoutId);
          delete window[callbackName];
          if (script && script.parentNode) {
            script.parentNode.removeChild(script);
          }
          resolve(response);
        };

        // Create script tag
        const script = document.createElement('script');
        
        const encodedBody = encodeURIComponent(JSON.stringify(finalBody));
        const url = `${BASE_URL}?action=${action}&postBody=${encodedBody}&callback=${callbackName}`;

        script.src = url;
        
        // Error handling
        script.onerror = () => {
          clearTimeout(timeoutId);
          delete window[callbackName];
          if (script && script.parentNode) {
            script.parentNode.removeChild(script);
          }
          resolve({ success: false, message: 'Gagal menghubungi Google Apps Script via JSONP.' });
        };

        document.body.appendChild(script);

        // Timeout fallback
        timeoutId = setTimeout(() => {
          delete window[callbackName];
          if (script && script.parentNode) {
            script.parentNode.removeChild(script);
          }
          resolve({ success: false, message: 'Koneksi ke Google Apps Script timeout.' });
        }, 20000);
      });
    }
  },

  // Get Orders
  async getOrders() {
    return this.request('/api/orders', {
      method: 'GET'
    });
  },

  // 3. Create Order
  async createOrder(orderData) {
    return this.request('/api/orders', {
      method: 'POST',
      body: JSON.stringify(orderData)
    });
  },

  // 4. Update Order Status
  async updateOrderStatus(orderId, status) {
    return this.request(`/api/orders/${orderId}/status`, {
      method: 'PUT',
      body: JSON.stringify({ status })
    });
  },

  // 4b. Update Order Customer Data
  async updateOrderCustomer(orderId, customerData) {
    return this.request(`/api/orders/${orderId}`, {
      method: 'PUT',
      body: JSON.stringify(customerData)
    });
  },

  // 5. Get Users
  async getUsers() {
    return this.request('/api/users', {
      method: 'GET'
    });
  },

  // 6. Create User (Active License)
  async createUser(email, password, paket) {
    return this.request('/api/users', {
      method: 'POST',
      body: JSON.stringify({ email, password, paket })
    });
  },

  // 7. Extend User Expired Time
  async extendUser(userId, days) {
    return this.request(`/api/users/${userId}/expired`, {
      method: 'PUT',
      body: JSON.stringify({ days })
    });
  },

  // 8. Reset User HWID
  async resetHWID(userId) {
    return this.request(`/api/users/${userId}/reset-hwid`, {
      method: 'PUT'
    });
  },

  // 9. Delete User
  async deleteUser(userId) {
    return this.request(`/api/users/${userId}`, {
      method: 'DELETE'
    });
  },

  // 9b. Delete Order
  async deleteOrder(orderId) {
    return this.request(`/api/orders/${orderId}`, {
      method: 'DELETE'
    });
  },

  // 10. Get Settings
  async getSettings() {
    return this.request('/api/settings', {
      method: 'GET'
    });
  },

  // 11. Save Settings Bulk
  async saveSettings(settings) {
    return this.request('/api/settings/bulk', {
      method: 'POST',
      body: JSON.stringify({ settings })
    });
  },

  // 12. User Login
  async userLogin(email, password) {
    return this.request('/api/user/login', {
      method: 'POST',
      body: JSON.stringify({ email, password })
    });
  },

  // 13. Test Telegram Connection
  async testTelegram(token, chatId) {
    if (isAppsScript) {
      try {
        const message = `🤖 *AMB Media — Test Notification*\n\nHore! Koneksi Telegram Bot Anda berhasil dikonfigurasi dengan sukses.\n\n🕒 Waktu: ${new Date().toLocaleString('id-ID', { timeZone: 'Asia/Jakarta' })} WIB\n🟢 Status: AKTIF & SIAP`;
        const res = await fetch(`https://api.telegram.org/bot${token}/sendMessage`, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            chat_id: chatId,
            text: message,
            parse_mode: 'HTML'
          })
        });
        const data = await res.json();
        return { success: data.ok, message: data.ok ? 'Pesan tes berhasil dikirim!' : data.description };
      } catch (err) {
        return { success: false, message: err.message };
      }
    }

    return this.request('/api/telegram/test', {
      method: 'POST',
      body: JSON.stringify({ token, chatId })
    });
  },

  // 14. Get Telegram Chats
  async getTelegramChats(token) {
    if (isAppsScript) {
      try {
        const res = await fetch(`https://api.telegram.org/bot${token}/getUpdates`);
        const data = await res.json();
        if (!data.ok) {
          return { success: false, message: data.description };
        }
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
        return { success: true, chats };
      } catch (err) {
        return { success: false, message: err.message };
      }
    }

    return this.request('/api/telegram/get-chats', {
      method: 'POST',
      body: JSON.stringify({ token })
    });
  }
};

window.api = api;

// Android & Mobile Web UI Enhancements
document.addEventListener('DOMContentLoaded', () => {
  // 1. Optimize Viewport dynamic configuration for mobile browsers
  let metaViewport = document.querySelector('meta[name="viewport"]');
  if (!metaViewport) {
    metaViewport = document.createElement('meta');
    metaViewport.name = 'viewport';
    document.head.appendChild(metaViewport);
  }
  metaViewport.setAttribute('content', 'width=device-width, initial-scale=1.0, maximum-scale=5.0, viewport-fit=cover');

  // 2. Inject Optimized Styles for Android / iOS Mobile Browsers
  const mobileStyleId = 'amb-mobile-optimized-styles';
  if (!document.getElementById(mobileStyleId)) {
    const styleEl = document.createElement('style');
    styleEl.id = mobileStyleId;
    styleEl.innerHTML = `
      /* Hilangkan tap highlight biru di mobile browsers */
      a, button, select, input, textarea, [onclick] {
        -webkit-tap-highlight-color: transparent !important;
      }

      /* Optimasi touch action untuk responsiveness tombol */
      button, a, .tab-btn, [role="button"] {
        touch-action: manipulation !important;
      }

      /* Hindari auto-zoom di mobile browser saat focus input dengan font-size minimal 16px */
      @media screen and (max-width: 768px) {
        input, select, textarea {
          font-size: 16px !important;
        }
      }

      /* Dukungan Safe Area (Notch / Kamera Depan) di Android / iOS */
      body {
        padding-top: env(safe-area-inset-top, 0px);
        padding-bottom: env(safe-area-inset-bottom, 0px);
        padding-left: env(safe-area-inset-left, 0px);
        padding-right: env(safe-area-inset-right, 0px);
      }

      /* Perbaiki scrollbar kustom agar tidak menutupi konten di layar kecil */
      @media screen and (max-width: 640px) {
        ::-webkit-scrollbar {
          width: 4px;
          height: 4px;
        }
      }
    `;
    document.head.appendChild(styleEl);
  }
});
