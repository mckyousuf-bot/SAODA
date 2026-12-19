const CONFIG = {
  API_URL: 'https://script.google.com/macros/s/AKfycbwGKzpNAi8exQEVOw9QMa430pCK6vawUMKkh1fyf9bxOsjRTMYKBpsS75CXN56lIUuA3Q/exec',
  DB_NAME: 'SaodaOfflineDB',
  DB_VERSION: 1
};

let db = null;
let productsCache = [];

function logMsg(text) {
  const el = document.getElementById('log');
  const time = new Date().toLocaleTimeString('bn-BD');
  el.innerHTML = `<div>[${time}] ${text}</div>` + el.innerHTML;
}

function openDB() {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(CONFIG.DB_NAME, CONFIG.DB_VERSION);
    req.onupgradeneeded = (e) => {
      const d = e.target.result;
      if (!d.objectStoreNames.contains('products')) d.createObjectStore('products', { keyPath: 'Product ID' });
      if (!d.objectStoreNames.contains('pending_orders')) d.createObjectStore('pending_orders', { keyPath: 'Order ID' });
      if (!d.objectStoreNames.contains('stock_history')) d.createObjectStore('stock_history', { keyPath: 'History ID' });
      if (!d.objectStoreNames.contains('meta')) d.createObjectStore('meta', { keyPath: 'key' });
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

function txStore(storeName, mode = 'readonly') {
  return db.transaction(storeName, mode).objectStore(storeName);
}

function getAll(storeName) {
  return new Promise((resolve) => {
    const req = txStore(storeName).getAll();
    req.onsuccess = () => resolve(req.result || []);
  });
}

function putItem(storeName, item) {
  return new Promise((resolve) => {
    const req = txStore(storeName, 'readwrite').put(item);
    req.onsuccess = () => resolve(true);
  });
}

function deleteItem(storeName, key) {
  return new Promise((resolve) => {
    const req = txStore(storeName, 'readwrite').delete(key);
    req.onsuccess = () => resolve(true);
  });
}

function normalizeProduct(row, idx = 0) {
  const price = Number(row['Discount Price'] || row['Selling Price'] || 0);
  const stock = Number(row['Stock Quantity'] ?? 0);
  return {
    'Product ID': String(row['Product ID'] ?? `P-${Date.now()}-${idx}`),
    'Product Name': String(row['Product Name'] || 'Unnamed Product').trim(),
    'SKU': String(row['SKU'] || ''),
    'Store Name': String(row['Store Name'] || 'Saoda Official'),
    'Purchase Price': Number(row['Purchase Price'] || 0),
    'Selling Price': Number(row['Selling Price'] || price),
    'Discount Price': Number(row['Discount Price'] || 0),
    'Stock Quantity': Number.isFinite(stock) ? stock : 0,
    'Low Stock Level': Number(row['Low Stock Level'] ?? 10),
    'Status': String(row['Status'] || 'Active')
  };
}

async function renderProducts(filter = '') {
  productsCache = await getAll('products');
  const q = filter.trim().toLowerCase();
  const list = productsCache.filter(p =>
    !q ||
    p['Product Name'].toLowerCase().includes(q) ||
    p['SKU'].toLowerCase().includes(q) ||
    p['Store Name'].toLowerCase().includes(q)
  );

  const tbody = document.getElementById('productTableBody');
  const select = document.getElementById('orderProductSelect');
  tbody.innerHTML = '';
  select.innerHTML = '';

  list.forEach(p => {
    const price = p['Discount Price'] > 0 && p['Discount Price'] < p['Selling Price']
      ? p['Discount Price']
      : p['Selling Price'];
    const low = p['Stock Quantity'] <= p['Low Stock Level'];
    tbody.innerHTML += `
      <tr>
        <td><strong>${p['Product ID']}</strong><br><span class="muted">${p['SKU']}</span></td>
        <td>${p['Product Name']}<br><span class="muted">${p['Store Name']}</span></td>
        <td>৳${price}</td>
        <td style="color:${low ? '#b91c1c' : '#15803d'}; font-weight:700;">${p['Stock Quantity']}</td>
        <td><button onclick="quickSelect('${p['Product ID']}')">সিলেক্ট</button></td>
      </tr>
    `;
    const opt = document.createElement('option');
    opt.value = p['Product ID'];
    opt.textContent = `${p['Product Name']} (স্টক: ${p['Stock Quantity']})`;
    select.appendChild(opt);
  });

  const pending = await getAll('pending_orders');
  const badge = document.getElementById('pendingCount');
  badge.textContent = `Pending: ${pending.length}`;
  badge.style.background = pending.length ? '#d97706' : '#334155';
}

window.quickSelect = (id) => {
  document.getElementById('orderProductSelect').value = id;
  document.getElementById('orderQty').focus();
};

async function importExcel(file) {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array' });

  if (wb.Sheets['Products']) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets['Products']);
    for (let i = 0; i < rows.length; i++) {
      await putItem('products', normalizeProduct(rows[i], i));
    }
    logMsg(`Excel থেকে ${rows.length}টি প্রোডাক্ট IndexedDB-তে লোড হয়েছে।`);
  }
  if (wb.Sheets['Stock_History']) {
    const hist = XLSX.utils.sheet_to_json(wb.Sheets['Stock_History']);
    for (let i = 0; i < hist.length; i++) {
      const h = hist[i];
      if (h['History ID']) await putItem('stock_history', h);
    }
  }
  await renderProducts(document.getElementById('searchInput').value);
}

async function exportUpdatedExcel() {
  const wb = XLSX.utils.book_new();
  const prods = await getAll('products');
  const orders = await getAll('pending_orders');
  const hist = await getAll('stock_history');

  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(prods), 'Products');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(orders), 'Pending_Orders');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(hist), 'Stock_History');

  const stamp = new Date().toISOString().slice(0, 10);
  XLSX.writeFile(wb, `Saoda_Offline_Backup_${stamp}.xlsx`);
  logMsg('আপডেটেড Excel ব্যাকআপ ডাউনলোড হয়েছে।');
}

async function createOfflineOrder() {
  const pid = document.getElementById('orderProductSelect').value;
  const qty = Math.max(1, Number(document.getElementById('orderQty').value || 1));
  const delivery = Number(document.getElementById('deliveryCharge').value || 0);
  const name = document.getElementById('customerName').value.trim() || 'Walk-in Customer';
  const phone = document.getElementById('customerPhone').value.trim();
  const district = document.getElementById('customerDistrict').value.trim() || 'ঢাকা';

  const prod = productsCache.find(p => String(p['Product ID']) === String(pid));
  if (!prod) return alert('প্রোডাক্ট পাওয়া যায়নি।');
  if (prod['Stock Quantity'] < qty) return alert('পর্যাপ্ত স্টক নেই!');

  const prevStock = prod['Stock Quantity'];
  const newStock = prevStock - qty;
  prod['Stock Quantity'] = newStock;
  await putItem('products', prod);

  const unitPrice = prod['Discount Price'] > 0 && prod['Discount Price'] < prod['Selling Price']
    ? prod['Discount Price']
    : prod['Selling Price'];
  const subtotal = unitPrice * qty;
  const orderId = `OFF-ORD-${Date.now()}`;
  const nowIso = new Date().toISOString();

  const order = {
    'Order ID': orderId,
    'Order Date': nowIso,
    'Customer Name': name,
    'Phone': phone,
    'District': district,
    'Items': `${prod['Product Name']} (${qty}x)`,
    'Subtotal': subtotal,
    'Delivery Charge': delivery,
    'Grand Total': subtotal + delivery,
    'Store Name': prod['Store Name'],
    'Order Status': 'Pending Offline Sync',
    'Order Source': 'PWA-Offline'
  };

  await putItem('pending_orders', order);
  await putItem('stock_history', {
    'History ID': `STK-${Date.now()}`,
    'Product ID': prod['Product ID'],
    'SKU': prod['SKU'],
    'Change Type': 'Offline Order Deduction',
    'Quantity': -qty,
    'Reference Order ID': orderId,
    'Notes': `অফলাইন স্টক: ${prevStock} -> ${newStock}`,
    'Created At': nowIso
  });

  logMsg(`অর্ডার ${orderId} সেভ হয়েছে (${prod['Product Name']} x${qty}, স্টক ${prevStock}→${newStock})।`);
  await renderProducts(document.getElementById('searchInput').value);

  if (navigator.onLine) syncPendingOrders();
}

async function syncPendingOrders() {
  if (!navigator.onLine) return logMsg('অফলাইনে আছেন—ইন্টারনেট ফিরলে অটো-সিঙ্ক হবে।');
  const pending = await getAll('pending_orders');
  if (!pending.length) return;

  for (const order of pending) {
    try {
      const res = await fetch(CONFIG.API_URL, {
        method: 'POST',
        body: JSON.stringify({ action: 'SYNC_OFFLINE_ORDER', payload: order })
      });
      if (res.ok) {
        await deleteItem('pending_orders', order['Order ID']);
        logMsg(`সিঙ্ক সফল: ${order['Order ID']} Google Sheets-এ গেছে।`);
      }
    } catch (err) {
      logMsg(`সিঙ্ক ব্যর্থ (${order['Order ID']}): পরে আবার চেষ্টা হবে।`);
    }
  }
  await renderProducts(document.getElementById('searchInput').value);
}

async function pullProductsFromSheets() {
  if (!navigator.onLine) return alert('অনলাইনে থাকুন।');
  try {
    const res = await fetch(`${CONFIG.API_URL}?action=GET_PRODUCTS`);
    const data = await res.json();
    const list = Array.isArray(data) ? data : (data.products || []);
    for (let i = 0; i < list.length; i++) {
      await putItem('products', normalizeProduct(list[i], i));
    }
    logMsg(`Google Sheets থেকে ${list.length}টি প্রোডাক্ট আপডেট হয়েছে।`);
    await renderProducts(document.getElementById('searchInput').value);
  } catch (e) {
    logMsg('Sheets থেকে প্রোডাক্ট আনতে সমস্যা হয়েছে (doGet JSON সাপোর্ট চেক করুন)।');
  }
}

function updateNetBadge() {
  const el = document.getElementById('netStatus');
  const online = navigator.onLine;
  el.textContent = online ? 'Online' : 'Offline';
  el.className = online ? 'badge' : 'badge offline';
}

window.addEventListener('online', () => {
  updateNetBadge();
  logMsg('ইন্টারনেট যুক্ত হয়েছে—অটো-সিঙ্ক শুরু হচ্ছে...');
  syncPendingOrders();
});
window.addEventListener('offline', updateNetBadge);

(async function init() {
  db = await openDB();
  updateNetBadge();
  await renderProducts();

  document.getElementById('excelInput').addEventListener('change', (e) => {
    if (e.target.files[0]) importExcel(e.target.files[0]);
  });
  document.getElementById('exportExcelBtn').addEventListener('click', exportUpdatedExcel);
  document.getElementById('saveOrderBtn').addEventListener('click', createOfflineOrder);
  document.getElementById('syncNowBtn').addEventListener('click', syncPendingOrders);
  document.getElementById('pullSheetsBtn').addEventListener('click', pullProductsFromSheets);
  document.getElementById('searchInput').addEventListener('input', (e) => renderProducts(e.target.value));

  if ('serviceWorker' in navigator) navigator.serviceWorker.register('./sw.js').catch(() => {});
  if (navigator.onLine) syncPendingOrders();
})();
