/**
 * ============================================================================
 * KOPIKITA POS - GOOGLE SHEETS DATABASE SETUP & BACKEND API (Code.gs)
 * ============================================================================
 * Cara Penggunaan:
 * 1. Buka Google Sheets baru, lalu klik menu: Ekstensi (Extensions) > Apps Script.
 * 2. Hapus kode default, lalu tempel (paste) seluruh kode ini ke file Code.gs.
 * 3. Simpan (Ctrl+S), pilih fungsi "setupDatabase" pada dropdown toolbar atas,
 *    lalu klik "Jalankan" (Run) dan berikan izin akses (Authorize).
 * 4. Semua sheet (Produk, Transaksi, Pengeluaran, Modal_Cash, Pengaturan, Users)
 *    akan otomatis dibuat beserta data contoh awal.
 * ============================================================================
 */

// Opsional: Jika script berdiri sendiri (bukan bound ke Spreadsheet), isi ID Spreadsheet di sini.
// Jika script dibuat lewat menu Ekstensi > Apps Script di dalam Google Sheets, biarkan kosong ('').
const SPREADSHEET_ID = '';

// Nama-nama Sheet (Tabel Database)
const SHEETS = {
  PRODUK: 'Produk',
  TRANSAKSI: 'Transaksi',
  PENGELUARAN: 'Pengeluaran',
  MODAL_CASH: 'Modal_Cash',
  PENGATURAN: 'Pengaturan',
  USERS: 'Users'
};

/**
 * Helper untuk mendapatkan instance Spreadsheet aktif
 */
function getSpreadsheet() {
  if (SPREADSHEET_ID && SPREADSHEET_ID.trim() !== '') {
    return SpreadsheetApp.openById(SPREADSHEET_ID);
  }
  return SpreadsheetApp.getActiveSpreadsheet();
}

/**
 * ============================================================================
 * 1. SETUP DATABASE OTOMATIS
 * Jalankan fungsi ini SEKALI saja untuk membuat seluruh tabel & data awal.
 * Aman dijalankan ulang (tidak akan menimpa data yang sudah ada).
 * ============================================================================
 */
function setupDatabase() {
  const ss = getSpreadsheet();
  if (!ss) {
    throw new Error('Spreadsheet tidak ditemukan. Pastikan script dibuka dari Google Sheets atau isi SPREADSHEET_ID.');
  }

  // Definisi skema kolom tiap sheet
  const schemas = [
    {
      name: SHEETS.PRODUK,
      headers: ['ID', 'Nama', 'Kategori', 'Harga_Jual', 'HPP', 'Stok', 'Warna', 'Foto_Base64_URL', 'Resep_JSON', 'Varian_Ice_Hot', 'HPP_Hot', 'Harga_Hot', 'HPP_Ice', 'Harga_Ice'],
      widths: [70, 180, 110, 110, 110, 80, 120, 180, 250, 110, 100, 110, 100, 110]
    },
    {
      name: SHEETS.TRANSAKSI,
      headers: ['ID_Trx', 'Tanggal_ISO', 'Kasir', 'Items_JSON', 'Subtotal', 'Diskon', 'Total', 'Metode', 'Tunai', 'Kembalian', 'Status', 'Alasan_Batal', 'Keterangan_Diskon', 'Nama_Pelanggan', 'Lokasi_Duduk'],
      widths: [160, 170, 130, 300, 100, 90, 110, 100, 100, 100, 100, 220, 150, 160, 150]
    },
    {
      name: SHEETS.PENGELUARAN,
      headers: ['ID', 'Tanggal', 'Keterangan', 'Kategori', 'Nominal'],
      widths: [120, 110, 240, 150, 120]
    },
    {
      name: SHEETS.MODAL_CASH,
      headers: ['ID', 'Tanggal', 'Keterangan', 'Kasir', 'Nominal'],
      widths: [120, 110, 240, 140, 120]
    },
    {
      name: SHEETS.PENGATURAN,
      headers: ['Kunci', 'Nilai'],
      widths: [160, 350]
    },
    {
      name: SHEETS.USERS,
      headers: ['Username', 'Password', 'Role', 'Nama_Lengkap'],
      widths: [130, 130, 100, 180]
    }
  ];

  // Buat sheet & format header
  schemas.forEach(schema => {
    let sheet = ss.getSheetByName(schema.name);
    if (!sheet) {
      sheet = ss.insertSheet(schema.name);
    }

    // Jika baris 1 kosong, tulis header & beri styling
    if (sheet.getLastRow() === 0) {
      const headerRange = sheet.getRange(1, 1, 1, schema.headers.length);
      headerRange.setValues([schema.headers]);
      headerRange
        .setBackground('#0a5c5b') // Warna Dark Teal sesuai tema aplikasi
        .setFontColor('#ffffff')
        .setFontWeight('bold')
        .setHorizontalAlignment('center')
        .setVerticalAlignment('middle');
      sheet.setRowHeight(1, 32);
      sheet.setFrozenRows(1);

      // Atur lebar tiap kolom agar rapi
      schema.widths.forEach((w, idx) => {
        sheet.setColumnWidth(idx + 1, w);
      });
    }
  });

  // Migrasi otomatis: pastikan sheet Produk lama memiliki kolom Varian Ice & Hot
  const prodSheet = ss.getSheetByName(SHEETS.PRODUK);
  if (prodSheet && prodSheet.getLastRow() >= 1) {
    ensureProductVariantColumns_(prodSheet);
  }

  // Migrasi otomatis: pastikan sheet Transaksi lama memiliki kolom Status, Alasan_Batal & Keterangan_Diskon
  const trxSheet = ss.getSheetByName(SHEETS.TRANSAKSI);
  if (trxSheet && trxSheet.getLastRow() >= 1) {
    ensureTransactionStatusColumns_(trxSheet);
    trxSheet.getRange(2, 14, Math.max(1, trxSheet.getMaxRows() - 1), 2).setNumberFormat('@');
  }

  // Pastikan format Plain Text (@) pada kolom sensitif agar angka '0' di depan (No. HP / PIN Password) tidak hilang
  const setSheet = ss.getSheetByName(SHEETS.PENGATURAN);
  if (setSheet) {
    setSheet.getRange(2, 2, Math.max(1, setSheet.getMaxRows() - 1), 1).setNumberFormat('@');
  }
  const userSheet = ss.getSheetByName(SHEETS.USERS);
  if (userSheet) {
    userSheet.getRange(2, 2, Math.max(1, userSheet.getMaxRows() - 1), 1).setNumberFormat('@');
  }

  // Isi Data Awal (Seed Data) jika tabel masih kosong (hanya ada header)
  seedInitialData_(ss);

  // Hapus "Sheet1" bawaan jika kosong dan sheet lain sudah dibuat
  const defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 1 && defaultSheet.getLastRow() === 0) {
    ss.deleteSheet(defaultSheet);
  }

  Logger.log('✅ Setup Database KopiKita POS selesai!');
  try {
    SpreadsheetApp.getUi().alert('✅ Database KopiKita POS berhasil disiapkan!');
  } catch (e) {
    // Abaikan jika dijalankan langsung dari editor Apps Script tanpa UI Spreadsheet
  }
}

/**
 * Mengisi data contoh awal pada masing-masing sheet (hanya jika masih kosong)
 */
function seedInitialData_(ss) {
  // 1. Seed Produk
  const prodSheet = ss.getSheetByName(SHEETS.PRODUK);
  if (prodSheet.getLastRow() === 1) {
    const initialProducts = [
      ['P01', 'Espresso', 'Coffee', 15000, 5000, 100, 'bg-stone-700', '', '', true, 5000, 15000, 6500, 18000],
      ['P02', 'Americano', 'Coffee', 18000, 6000, 95, 'bg-stone-600', '', '', true, 6000, 18000, 7500, 20000],
      ['P03', 'Caffe Latte', 'Coffee', 23000, 9500, 50, 'bg-amber-600', '', '', true, 9500, 23000, 11000, 26000],
      ['P04', 'Cappuccino', 'Coffee', 23000, 9500, 4, 'bg-amber-700', '', '', true, 9500, 23000, 11000, 26000],
      ['P05', 'Caramel Macchiato', 'Coffee', 28000, 11500, 30, 'bg-yellow-600', '', '', true, 11500, 28000, 13000, 31000],
      ['P06', 'Matcha Latte', 'Non-Coffee', 26000, 10500, 40, 'bg-emerald-500', '', '', true, 10500, 26000, 12000, 29000],
      ['P07', 'Taro Latte', 'Non-Coffee', 23000, 8500, 35, 'bg-purple-500', '', '', true, 8500, 23000, 10000, 26000],
      ['P08', 'Lemon Tea', 'Non-Coffee', 15000, 4500, 60, 'bg-amber-400', '', '', true, 4500, 15000, 6000, 18000],
      ['P09', 'Croissant Butter', 'Pastry', 20000, 10000, 15, 'bg-orange-400', '', '', false, 10000, 20000, 10000, 20000],
      ['P10', 'Almond Croissant', 'Pastry', 25000, 12000, 10, 'bg-orange-500', '', '', false, 12000, 25000, 12000, 25000],
      ['P11', 'Cheesecake Slice', 'Dessert', 35000, 15000, 8, 'bg-yellow-500', '', '', false, 15000, 35000, 15000, 35000],
      ['P12', 'Brownies', 'Dessert', 20000, 8000, 2, 'bg-amber-900', '', '', false, 8000, 20000, 8000, 20000]
    ];
    prodSheet.getRange(2, 1, initialProducts.length, 14).setValues(initialProducts);
    prodSheet.getRange(2, 4, initialProducts.length, 2).setNumberFormat('#,##0');
    prodSheet.getRange(2, 11, initialProducts.length, 4).setNumberFormat('#,##0');
  }

  // 2. Seed Pengeluaran
  const expSheet = ss.getSheetByName(SHEETS.PENGELUARAN);
  if (expSheet.getLastRow() === 1) {
    const todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const initialExpenses = [
      ['E1', todayStr, 'Token Listrik Outlet', 'Operasional', 150000],
      ['E2', todayStr, 'Es Batu Kristal & Susu', 'Bahan Baku Ekstra', 85000]
    ];
    expSheet.getRange(2, 2, initialExpenses.length, 1).setNumberFormat('@');
    expSheet.getRange(2, 1, initialExpenses.length, 5).setValues(initialExpenses);
    expSheet.getRange(2, 5, initialExpenses.length, 1).setNumberFormat('#,##0');
  }

  // 2B. Seed Modal Cash Awal
  const mcSheet = ss.getSheetByName(SHEETS.MODAL_CASH);
  if (mcSheet && mcSheet.getLastRow() === 1) {
    const todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const initialCashModals = [
      ['MC1', todayStr, 'Modal Awal Kembalian Shift Pagi', 'Kasir 1', 200000]
    ];
    mcSheet.getRange(2, 2, initialCashModals.length, 1).setNumberFormat('@');
    mcSheet.getRange(2, 1, initialCashModals.length, 5).setValues(initialCashModals);
    mcSheet.getRange(2, 5, initialCashModals.length, 1).setNumberFormat('#,##0');
  }

  // 3. Seed Pengaturan (dan lengkapi kunci baru jika migrasi dari versi lama)
  const setSheet = ss.getSheetByName(SHEETS.PENGATURAN);
  const defaultSettings = [
    ['shopName', 'KopiKita'],
    ['shopLogo', ''],
    ['shopAddress', 'Jl. Sudirman No. 123, Jakarta'],
    ['shopPhone', '08123456789'],
    ['productCategories', JSON.stringify(['Coffee', 'Non-Coffee', 'Pastry', 'Dessert', 'Makanan', 'Lainnya'])]
  ];
  if (setSheet.getLastRow() === 1) {
    setSheet.getRange(2, 1, defaultSettings.length, 2).setNumberFormat('@').setValues(defaultSettings);
  } else {
    const existingKeys = setSheet.getRange(2, 1, setSheet.getLastRow() - 1, 1).getValues().flat().map(String);
    defaultSettings.forEach(([k, v]) => {
      if (existingKeys.indexOf(k) === -1) {
        const nextRow = setSheet.getLastRow() + 1;
        setSheet.getRange(nextRow, 1, 1, 2).setNumberFormat('@').setValues([[k, v]]);
      }
    });
  }

  // 4. Seed Users (Untuk fitur Portal Owner & Portal Kasir)
  const userSheet = ss.getSheetByName(SHEETS.USERS);
  if (userSheet.getLastRow() === 1) {
    const initialUsers = [
      ['admin', 'admin123', 'admin', 'Owner KopiKita'],
      ['kasir', 'kasir123', 'kasir', 'Kasir 1']
    ];
    userSheet.getRange(2, 1, initialUsers.length, 4).setNumberFormat('@').setValues(initialUsers);
  }
}

/**
 * ============================================================================
 * 2. WEB APP ENTRY POINTS (REST API untuk frontend di GitHub Pages)
 * Tidak menyajikan HTML, sehingga fungsi di script ini tidak bisa dipanggil
 * lewat google.script.run dari luar.
 * ============================================================================
 */
const SESSION_TTL = 21600;        // 6 jam, diperpanjang tiap request
const MAX_LOGIN_FAILS = 10;       // per role, terkunci 10 menit
const DEFAULT_PASSWORDS = ['admin123', 'kasir123'];
const OWNER_ONLY = ['savePortalCredentials', 'updateProductHpp'];

function doGet() {
  return jsonResponse_({ success: true, result: 'KopiKita POS API aktif' });
}

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const action = payload.action;
    const data = payload.data || {};

    if (action === 'login') return jsonResponse_({ success: true, result: login_(data) });

    const role = checkSession_(payload.token);
    if (!role) return jsonResponse_({ success: false, code: 'AUTH', error: 'Sesi habis, silakan login lagi.' });

    // Kasir hanya boleh menyimpan daftar kategori, bukan pengaturan toko lainnya
    const onlyCategories = action === 'saveSettings' && Object.keys(data).join() === 'productCategories';
    if (role !== 'admin' && (OWNER_ONLY.indexOf(action) > -1 || (action === 'saveSettings' && !onlyCategories))) {
      throw new Error('Hanya Owner yang boleh melakukan ini.');
    }

    let result;
    switch (action) {
      case 'getAllData': result = getAllData(); break;
      case 'getRev': result = rev_(); break;
      case 'saveProduct': result = saveProduct(data); break;
      case 'deleteProduct': result = deleteProduct(data.id); break;
      case 'updateProductHpp': result = updateProductHpp(data.id, data.hppPayload, data.recipe); break;
      case 'saveTransaction': result = saveTransaction(data); break;
      case 'updateTransaction': result = updateTransaction(data); break;
      case 'cancelTransaction': result = cancelTransaction(data.id, data.reason); break;
      case 'addExpense': result = addExpense(data); break;
      case 'deleteExpense': result = deleteExpense(data.id); break;
      case 'addCashModal': result = addCashModal(data); break;
      case 'deleteCashModal': result = deleteCashModal(data.id); break;
      case 'saveSettings': result = saveSettings(data); break;
      case 'savePortalCredentials':
        result = savePortalCredentials(data);
        // Ganti password mengeluarkan semua sesi lain
        bumpAuthVersion_();
        result.token = createSession_(role);
        break;
      default:
        throw new Error('Action tidak dikenal: ' + action);
    }

    // Tandai ada perubahan supaya perangkat lain tahu harus sinkron
    if (action !== 'getAllData' && action !== 'getRev') {
      PropertiesService.getScriptProperties().setProperty('DATA_REV', Utilities.getUuid());
    }

    return jsonResponse_({ success: true, result: result });
  } catch (err) {
    return jsonResponse_({ success: false, error: err.message });
  }
}

function login_(data) {
  const role = data.role === 'admin' ? 'admin' : 'kasir';
  const cache = CacheService.getScriptCache();
  const failKey = 'fail_' + role;
  const fails = Number(cache.get(failKey)) || 0;
  if (fails >= MAX_LOGIN_FAILS) throw new Error('Terlalu banyak percobaan. Coba lagi 10 menit lagi.');

  const creds = getPortalCredentials_(getSpreadsheet());
  const expected = role === 'admin' ? creds.ownerPassword : creds.kasirPassword;
  if (String(data.password || '') !== expected) {
    cache.put(failKey, String(fails + 1), 600);
    throw new Error('Password salah!');
  }
  if (DEFAULT_PASSWORDS.indexOf(expected) > -1) {
    throw new Error('Password masih bawaan. Ganti dulu di sheet Users.');
  }
  cache.remove(failKey);
  // Data ikut dikirim supaya login cukup satu kali bolak-balik
  return { token: createSession_(role), name: role === 'admin' ? creds.ownerName : creds.kasirName, data: getAllData(60) };
}

function rev_() {
  return PropertiesService.getScriptProperties().getProperty('DATA_REV') || '0';
}

function authVersion_() {
  return PropertiesService.getScriptProperties().getProperty('AUTH_VERSION') || '0';
}

function bumpAuthVersion_() {
  PropertiesService.getScriptProperties().setProperty('AUTH_VERSION', String(Date.now()));
}

function createSession_(role) {
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put('s_' + token, role + '|' + authVersion_(), SESSION_TTL);
  return token;
}

function checkSession_(token) {
  if (!token) return null;
  const cache = CacheService.getScriptCache();
  const value = cache.get('s_' + token);
  if (!value) return null;
  const parts = value.split('|');
  if (parts[1] !== authVersion_()) return null;
  cache.put('s_' + token, value, SESSION_TTL);
  return parts[0];
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * ============================================================================
 * 3. OPERASI DATABASE (CRUD API)
 * Dipanggil dari frontend via google.script.run atau doPost
 * ============================================================================
 */

/**
 * Ambil seluruh data dari Google Sheets sekaligus (untuk inisialisasi aplikasi)
 */
// days diisi = hanya transaksi sekian hari terakhir + yang belum dibayar
function getAllData(days) {
  const ss = getSpreadsheet();
  const rev = rev_();
  let transactions = getTransactions_(ss);
  if (days) {
    const since = Date.now() - days * 86400000;
    transactions = transactions.filter(t => t.status === 'unpaid' || new Date(t.paidAt || t.date).getTime() >= since);
  }
  return {
    rev: rev,
    partial: Boolean(days),
    products: getProducts_(ss),
    transactions: transactions,
    expenses: getExpenses_(ss),
    cashModals: getCashModals_(ss),
    settings: getSettings_(ss),
    portalAuth: getPortalNames_(ss)
  };
}

function ensureProductVariantColumns_(prodSheet) {
  const lastCol = prodSheet.getLastColumn();
  if (lastCol < 14) {
    const headers = ['Varian_Ice_Hot', 'HPP_Hot', 'Harga_Hot', 'HPP_Ice', 'Harga_Ice'];
    const hRange = prodSheet.getRange(1, 10, 1, 5);
    hRange.setValues([headers]);
    hRange
      .setBackground('#0a5c5b')
      .setFontColor('#ffffff')
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
    prodSheet.setColumnWidth(10, 110);
    prodSheet.setColumnWidth(11, 100);
    prodSheet.setColumnWidth(12, 110);
    prodSheet.setColumnWidth(13, 100);
    prodSheet.setColumnWidth(14, 110);
  }
}

function getProducts_(ss) {
  const sheet = ss.getSheetByName(SHEETS.PRODUK);
  if (!sheet || sheet.getLastRow() <= 1) return [];
  const colCount = Math.max(9, sheet.getLastColumn());
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, colCount).getValues();
  return rows.filter(r => r[0] !== '').map(r => {
    let parsedRecipe = null;
    if (r[8]) {
      try { parsedRecipe = JSON.parse(r[8]); } catch (e) { parsedRecipe = null; }
    }
    const category = String(r[2]);
    const isBev = category.toLowerCase() === 'coffee' || category.toLowerCase() === 'non-coffee';
    const hasVariants = (colCount >= 10 && r[9] !== '' && r[9] !== null && r[9] !== undefined)
      ? (r[9] === true || String(r[9]).toUpperCase() === 'TRUE')
      : isBev;
    const basePrice = Number(r[3]) || 0;
    const baseHpp = Number(r[4]) || 0;
    const hppHot = (colCount >= 11 && r[10] !== '' && r[10] !== null) ? (Number(r[10]) || 0) : baseHpp;
    const priceHot = (colCount >= 12 && r[11] !== '' && r[11] !== null) ? (Number(r[11]) || 0) : basePrice;
    const hppIce = (colCount >= 13 && r[12] !== '' && r[12] !== null) ? (Number(r[12]) || 0) : (hasVariants && baseHpp > 0 ? baseHpp + 1500 : baseHpp);
    const priceIce = (colCount >= 14 && r[13] !== '' && r[13] !== null) ? (Number(r[13]) || 0) : (hasVariants && basePrice > 0 ? basePrice + 3000 : basePrice);

    return {
      id: String(r[0]),
      name: String(r[1]),
      category: category,
      hasVariants: hasVariants,
      price: hasVariants ? priceHot : basePrice,
      hpp: hasVariants ? hppHot : baseHpp,
      hppHot: hppHot,
      priceHot: priceHot,
      hppIce: hppIce,
      priceIce: priceIce,
      stock: Number(r[5]) || 0,
      color: String(r[6] || 'bg-teal-600'),
      image: r[7] ? String(r[7]) : null,
      recipe: parsedRecipe
    };
  });
}

/**
 * Helper: Normalisasi struktur item transaksi (termasuk pilihan Ice/Hot & catatan)
 */
function normalizeTransactionItems_(items) {
  if (!Array.isArray(items)) return [];
  return items.map(it => ({
    product: it.product || {},
    qty: Number(it.qty) || 1,
    temp: it.temp === 'Ice' || it.temp === 'Hot' ? it.temp : '',
    note: it.note ? String(it.note) : ''
  }));
}

function getTransactions_(ss) {
  const sheet = ss.getSheetByName(SHEETS.TRANSAKSI);
  if (!sheet || sheet.getLastRow() <= 1) return [];
  const colCount = Math.max(10, sheet.getLastColumn());
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, colCount).getValues();
  return rows.filter(r => r[0] !== '').map(r => {
    let parsedItems = [];
    if (r[3]) {
      try { parsedItems = JSON.parse(r[3]); } catch (e) { parsedItems = []; }
    }
    return {
      id: String(r[0]),
      date: r[1] instanceof Date ? r[1].toISOString() : String(r[1]),
      cashier: String(r[2]),
      items: normalizeTransactionItems_(parsedItems),
      subtotal: Number(r[4]) || 0,
      discount: Number(r[5]) || 0,
      total: Number(r[6]) || 0,
      method: String(r[7]),
      cash: Number(r[8]) || 0,
      change: Number(r[9]) || 0,
      status: r[10] ? String(r[10]) : 'completed',
      cancelReason: r[11] ? String(r[11]) : '',
      discountLabel: r[12] ? String(r[12]) : '',
      customerName: r[13] ? String(r[13]) : '',
      seatLocation: r[14] ? String(r[14]) : '',
      paidAt: r[15] instanceof Date ? r[15].toISOString() : String(r[15] || '')
    };
  });
}

function getExpenses_(ss) {
  const sheet = ss.getSheetByName(SHEETS.PENGELUARAN);
  if (!sheet || sheet.getLastRow() <= 1) return [];
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getValues();
  return rows.filter(r => r[0] !== '').map(r => ({
    id: String(r[0]),
    date: r[1] instanceof Date
      ? Utilities.formatDate(r[1], Session.getScriptTimeZone(), 'yyyy-MM-dd')
      : String(r[1]),
    desc: String(r[2]),
    category: String(r[3]),
    amount: Number(r[4]) || 0
  }));
}

function getCashModals_(ss) {
  const sheet = ss.getSheetByName(SHEETS.MODAL_CASH);
  if (!sheet || sheet.getLastRow() <= 1) return [];
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getValues();
  return rows.filter(r => r[0] !== '').map(r => ({
    id: String(r[0]),
    date: r[1] instanceof Date
      ? Utilities.formatDate(r[1], Session.getScriptTimeZone(), 'yyyy-MM-dd')
      : String(r[1]),
    desc: String(r[2]),
    cashier: String(r[3]),
    amount: Number(r[4]) || 0
  }));
}

function ensureCashModalSheet_(ss) {
  let sheet = ss.getSheetByName(SHEETS.MODAL_CASH);
  if (!sheet) {
    sheet = ss.insertSheet(SHEETS.MODAL_CASH);
    const headers = ['ID', 'Tanggal', 'Keterangan', 'Kasir', 'Nominal'];
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setValues([headers]);
    headerRange
      .setBackground('#0a5c5b')
      .setFontColor('#ffffff')
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
    sheet.setRowHeight(1, 32);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/**
 * Mengambil pengaturan toko (nama, logo, alamat, nomor HP) dari sheet Pengaturan
 */
function getSettings_(ss) {
  const defaults = {
    shopName: 'KopiKita',
    shopLogo: '',
    shopAddress: 'Jl. Sudirman No. 123, Jakarta',
    shopPhone: '08123456789',
    productCategories: JSON.stringify(['Coffee', 'Non-Coffee', 'Pastry', 'Dessert', 'Makanan', 'Lainnya'])
  };
  const sheet = ss.getSheetByName(SHEETS.PENGATURAN);
  if (!sheet || sheet.getLastRow() <= 1) return defaults;

  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
  rows.forEach(r => {
    const key = String(r[0] || '').trim();
    if (key) {
      defaults[key] = r[1] !== null && r[1] !== undefined ? String(r[1]) : '';
    }
  });
  return defaults;
}

/**
 * Mengambil kredensial Portal Owner & Portal Kasir dari sheet Users
 */
function getPortalCredentials_(ss) {
  const creds = {
    ownerName: 'Owner KopiKita',
    ownerPassword: 'admin123',
    kasirName: 'Kasir 1',
    kasirPassword: 'kasir123'
  };
  const sheet = ss.getSheetByName(SHEETS.USERS);
  if (!sheet || sheet.getLastRow() <= 1) return creds;

  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues();
  rows.forEach(r => {
    const role = String(r[2] || '').toLowerCase();
    if (role === 'admin' || role === 'owner') {
      creds.ownerPassword = r[1] ? String(r[1]) : creds.ownerPassword;
      creds.ownerName = r[3] ? String(r[3]) : creds.ownerName;
    } else if (role === 'kasir') {
      creds.kasirPassword = r[1] ? String(r[1]) : creds.kasirPassword;
      creds.kasirName = r[3] ? String(r[3]) : creds.kasirName;
    }
  });
  return creds;
}

// Hanya nama yang dikirim ke browser, password tidak pernah keluar dari server
function getPortalNames_(ss) {
  const creds = getPortalCredentials_(ss);
  return { ownerName: creds.ownerName, kasirName: creds.kasirName };
}

/**
 * Menyimpan perubahan Nama & Password Portal Owner / Kasir ke sheet Users
 */
function savePortalCredentials(creds) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = getSpreadsheet();
    let sheet = ss.getSheetByName(SHEETS.USERS);
    if (!sheet) {
      sheet = ss.insertSheet(SHEETS.USERS);
      sheet.getRange(1, 1, 1, 4).setValues([['Username', 'Password', 'Role', 'Nama_Lengkap']]);
    }

    const lastRow = sheet.getLastRow();
    const rows = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, 4).getValues() : [];

    let ownerRowIdx = -1;
    let kasirRowIdx = -1;
    rows.forEach((r, idx) => {
      const role = String(r[2] || '').toLowerCase();
      if (role === 'admin' || role === 'owner') ownerRowIdx = idx + 2;
      if (role === 'kasir') kasirRowIdx = idx + 2;
    });

    // Password kosong = tidak diubah
    const current = getPortalCredentials_(ss);
    const ownerPassword = String(creds.ownerPassword || current.ownerPassword);
    const kasirPassword = String(creds.kasirPassword || current.kasirPassword);
    [creds.ownerPassword, creds.kasirPassword].forEach(p => {
      if (p && (String(p).length < 4 || DEFAULT_PASSWORDS.indexOf(String(p)) > -1)) {
        throw new Error('Password minimal 4 karakter dan bukan password bawaan.');
      }
    });

    const ownerRow = ['admin', ownerPassword, 'admin', String(creds.ownerName || 'Owner KopiKita')];
    const kasirRow = ['kasir', kasirPassword, 'kasir', String(creds.kasirName || 'Kasir 1')];

    if (ownerRowIdx > -1) {
      sheet.getRange(ownerRowIdx, 1, 1, 4).setNumberFormat('@').setValues([ownerRow]);
    } else {
      const nextOwnerRow = sheet.getLastRow() + 1;
      sheet.getRange(nextOwnerRow, 1, 1, 4).setNumberFormat('@').setValues([ownerRow]);
    }

    if (kasirRowIdx > -1) {
      sheet.getRange(kasirRowIdx, 1, 1, 4).setNumberFormat('@').setValues([kasirRow]);
    } else {
      const nextKasirRow = sheet.getLastRow() + 1;
      sheet.getRange(nextKasirRow, 1, 1, 4).setNumberFormat('@').setValues([kasirRow]);
    }

    SpreadsheetApp.flush();
    return { status: 'saved' };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Tambah atau Update Produk
 */
function saveProduct(product) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const imageVal = product.image ? String(product.image) : '';
    if (imageVal.length > 49500) {
      throw new Error('Ukuran foto produk terlalu besar untuk sel Google Sheets. Gunakan gambar yang lebih kecil.');
    }

    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.PRODUK);
    ensureProductVariantColumns_(sheet);

    const lastRow = sheet.getLastRow();
    const recipeStr = product.recipe ? JSON.stringify(product.recipe) : '';
    const hasVariants = Boolean(product.hasVariants);
    const hppHot = Number(product.hppHot !== undefined ? product.hppHot : product.hpp) || 0;
    const priceHot = Number(product.priceHot !== undefined ? product.priceHot : product.price) || 0;
    const hppIce = Number(product.hppIce !== undefined ? product.hppIce : product.hpp) || 0;
    const priceIce = Number(product.priceIce !== undefined ? product.priceIce : product.price) || 0;
    const basePrice = hasVariants ? priceHot : (Number(product.price) || 0);
    const baseHpp = hasVariants ? hppHot : (Number(product.hpp) || 0);

    // Cari apakah ID produk sudah ada (Update)
    if (lastRow > 1) {
      const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat().map(String);
      const rowIndex = ids.indexOf(String(product.id));
      if (rowIndex > -1) {
        const targetRow = rowIndex + 2;
        const existingRecipe = sheet.getRange(targetRow, 9).getValue();
        sheet.getRange(targetRow, 1, 1, 14).setValues([[
          String(product.id),
          String(product.name),
          String(product.category),
          basePrice,
          baseHpp,
          // stock tidak dikirim = tidak diubah, pakai angka di sheet
          product.stock === undefined ? sheet.getRange(targetRow, 6).getValue() : (Number(product.stock) || 0),
          String(product.color || 'bg-teal-600'),
          imageVal,
          recipeStr || existingRecipe,
          hasVariants,
          hppHot,
          priceHot,
          hppIce,
          priceIce
        ]]);
        sheet.getRange(targetRow, 4, 1, 2).setNumberFormat('#,##0');
        sheet.getRange(targetRow, 11, 1, 4).setNumberFormat('#,##0');
        SpreadsheetApp.flush();
        return { status: 'updated', id: product.id };
      }
    }

    // Tambah produk baru (Insert)
    const nextRow = sheet.getLastRow() + 1;
    sheet.getRange(nextRow, 1, 1, 14).setValues([[
      String(product.id),
      String(product.name),
      String(product.category),
      basePrice,
      baseHpp,
      Number(product.stock) || 0,
      String(product.color || 'bg-teal-600'),
      imageVal,
      recipeStr,
      hasVariants,
      hppHot,
      priceHot,
      hppIce,
      priceIce
    ]]);
    sheet.getRange(nextRow, 4, 1, 2).setNumberFormat('#,##0');
    sheet.getRange(nextRow, 11, 1, 4).setNumberFormat('#,##0');
    SpreadsheetApp.flush();
    return { status: 'created', id: product.id };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Hapus Produk berdasarkan ID
 */
function deleteProduct(productId) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.PRODUK);
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { status: 'not_found' };

    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat().map(String);
    const rowIndex = ids.indexOf(String(productId));
    if (rowIndex > -1) {
      sheet.deleteRow(rowIndex + 2);
      SpreadsheetApp.flush();
      return { status: 'deleted', id: productId };
    }
    return { status: 'not_found' };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Update HPP, Harga Jual (Hot/Ice/Standar) & Resep pada Produk terpilih dari Kalkulator HPP
 */
function updateProductHpp(productId, hppPayload, recipeObj) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.PRODUK);
    ensureProductVariantColumns_(sheet);

    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) throw new Error('Data produk kosong.');

    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat().map(String);
    const rowIndex = ids.indexOf(String(productId));
    if (rowIndex === -1) throw new Error('Produk tidak ditemukan: ' + productId);

    const targetRow = rowIndex + 2;

    if (hppPayload && typeof hppPayload === 'object') {
      const basePrice = Math.round(Number(hppPayload.price) || 0);
      const baseHpp = Math.round(Number(hppPayload.hpp) || 0);
      const hasVariants = Boolean(hppPayload.hasVariants);
      const hppHot = Math.round(Number(hppPayload.hppHot !== undefined ? hppPayload.hppHot : baseHpp) || 0);
      const priceHot = Math.round(Number(hppPayload.priceHot !== undefined ? hppPayload.priceHot : basePrice) || 0);
      const hppIce = Math.round(Number(hppPayload.hppIce !== undefined ? hppPayload.hppIce : baseHpp) || 0);
      const priceIce = Math.round(Number(hppPayload.priceIce !== undefined ? hppPayload.priceIce : basePrice) || 0);

      sheet.getRange(targetRow, 4, 1, 2).setValues([[basePrice, baseHpp]]).setNumberFormat('#,##0');
      sheet.getRange(targetRow, 9).setValue(JSON.stringify(recipeObj || {}));
      sheet.getRange(targetRow, 10, 1, 5).setValues([[hasVariants, hppHot, priceHot, hppIce, priceIce]]);
      sheet.getRange(targetRow, 11, 1, 4).setNumberFormat('#,##0');
    } else {
      const numericHpp = Math.round(Number(hppPayload) || 0);
      sheet.getRange(targetRow, 5).setValue(numericHpp).setNumberFormat('#,##0');
      sheet.getRange(targetRow, 9).setValue(JSON.stringify(recipeObj || {}));
    }

    SpreadsheetApp.flush();
    return { status: 'updated', id: productId };
  } finally {
    lock.releaseLock();
  }
}

function idExists_(sheet, id) {
  const lastRow = sheet.getLastRow();
  return Boolean(id) && lastRow > 1 &&
    sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat().map(String).indexOf(String(id)) > -1;
}

/**
 * Simpan Transaksi Baru & Otomatis Kurangi Stok Produk
 */
function saveTransaction(trx) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet();
    const trxSheet = ss.getSheetByName(SHEETS.TRANSAKSI);
    const prodSheet = ss.getSheetByName(SHEETS.PRODUK);

    // Pastikan kolom Status, Alasan_Batal, Keterangan_Diskon, Nama_Pelanggan & Lokasi_Duduk tersedia
    ensureTransactionStatusColumns_(trxSheet);

    if (idExists_(trxSheet, trx.id)) return { status: 'saved', id: trx.id };

    const normalizedItems = normalizeTransactionItems_(trx.items || []);

    // 1. Catat transaksi ke sheet Transaksi (jaga format Plain Text pada Nama_Pelanggan & Lokasi_Duduk)
    const nextTrxRow = trxSheet.getLastRow() + 1;
    trxSheet.getRange(nextTrxRow, 1, 1, 4).setNumberFormat('@');
    trxSheet.getRange(nextTrxRow, 11, 1, 6).setNumberFormat('@');
    trxSheet.getRange(nextTrxRow, 1, 1, 16).setValues([[
      String(trx.id),
      trx.date || new Date().toISOString(),
      String(trx.cashier || 'Owner'),
      JSON.stringify(normalizedItems),
      Number(trx.subtotal) || 0,
      Number(trx.discount) || 0,
      Number(trx.total) || 0,
      String(trx.method || 'Cash'),
      Number(trx.cash) || 0,
      Number(trx.change) || 0,
      String(trx.status || 'completed'),
      String(trx.cancelReason || ''),
      String(trx.discountLabel || ''),
      String(trx.customerName || ''),
      String(trx.seatLocation || ''),
      String(trx.status || 'completed') === 'completed' ? String(trx.paidAt || trx.date || new Date().toISOString()) : ''
    ]]);
    trxSheet.getRange(nextTrxRow, 5, 1, 3).setNumberFormat('#,##0');
    trxSheet.getRange(nextTrxRow, 9, 1, 2).setNumberFormat('#,##0');

    // 2. Kurangi stok di sheet Produk
    const lastProdRow = prodSheet.getLastRow();
    if (lastProdRow > 1 && normalizedItems.length > 0) {
      const prodRange = prodSheet.getRange(2, 1, lastProdRow - 1, 6);
      const prodValues = prodRange.getValues();

      normalizedItems.forEach(item => {
        const prodId = item.product ? item.product.id : item.id;
        const qtySold = Number(item.qty) || 0;
        for (let i = 0; i < prodValues.length; i++) {
          if (String(prodValues[i][0]) === String(prodId)) {
            const currentStock = Number(prodValues[i][5]) || 0;
            prodValues[i][5] = Math.max(0, currentStock - qtySold);
            break;
          }
        }
      });

      // Tulis ulang kolom stok sekaligus agar cepat
      const updatedStocks = prodValues.map(row => [row[5]]);
      prodSheet.getRange(2, 6, updatedStocks.length, 1).setValues(updatedStocks);
    }

    SpreadsheetApp.flush();
    return { status: 'saved', id: trx.id };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Helper: Pastikan header kolom Status, Alasan_Batal, Keterangan_Diskon, Nama_Pelanggan & Lokasi_Duduk tersedia pada sheet Transaksi lama
 */
function ensureTransactionStatusColumns_(trxSheet) {
  const extraCols = [
    { col: 11, header: 'Status', width: 100 },
    { col: 12, header: 'Alasan_Batal', width: 220 },
    { col: 13, header: 'Keterangan_Diskon', width: 150 },
    { col: 14, header: 'Nama_Pelanggan', width: 160 },
    { col: 15, header: 'Lokasi_Duduk', width: 150 },
    { col: 16, header: 'Tanggal_Bayar', width: 170 }
  ];
  extraCols.forEach(item => {
    const cell = trxSheet.getRange(1, item.col);
    if (trxSheet.getLastColumn() < item.col || String(cell.getValue()).trim() === '') {
      cell.setValue(item.header)
        .setBackground('#0a5c5b')
        .setFontColor('#ffffff')
        .setFontWeight('bold')
        .setHorizontalAlignment('center')
        .setVerticalAlignment('middle');
      trxSheet.setColumnWidth(item.col, item.width);
    }
  });
}

/**
 * Batalkan Transaksi & Otomatis Kembalikan Stok Produk
 */
function cancelTransaction(trxId, reason) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet();
    const trxSheet = ss.getSheetByName(SHEETS.TRANSAKSI);
    const prodSheet = ss.getSheetByName(SHEETS.PRODUK);
    const lastRow = trxSheet.getLastRow();
    if (lastRow <= 1) throw new Error('Data transaksi kosong.');

    ensureTransactionStatusColumns_(trxSheet);

    const ids = trxSheet.getRange(2, 1, lastRow - 1, 1).getValues().flat().map(String);
    const rowIndex = ids.indexOf(String(trxId));
    if (rowIndex === -1) throw new Error('Transaksi tidak ditemukan: ' + trxId);

    const targetRow = rowIndex + 2;
    const currentStatus = String(trxSheet.getRange(targetRow, 11).getValue() || 'completed');
    if (currentStatus === 'cancelled') {
      return { status: 'already_cancelled', id: trxId };
    }

    // Ambil item transaksi untuk mengembalikan stok
    const itemsJson = trxSheet.getRange(targetRow, 4).getValue();
    let items = [];
    try { items = JSON.parse(itemsJson); } catch (e) { items = []; }

    const lastProdRow = prodSheet.getLastRow();
    if (lastProdRow > 1 && Array.isArray(items) && items.length > 0) {
      const prodRange = prodSheet.getRange(2, 1, lastProdRow - 1, 6);
      const prodValues = prodRange.getValues();

      items.forEach(item => {
        const prodId = item.product ? item.product.id : item.id;
        const qtyRestore = Number(item.qty) || 0;
        for (let i = 0; i < prodValues.length; i++) {
          if (String(prodValues[i][0]) === String(prodId)) {
            prodValues[i][5] = (Number(prodValues[i][5]) || 0) + qtyRestore;
            break;
          }
        }
      });

      const updatedStocks = prodValues.map(row => [row[5]]);
      prodSheet.getRange(2, 6, updatedStocks.length, 1).setValues(updatedStocks);
    }

    // Tandai transaksi sebagai dibatalkan
    trxSheet.getRange(targetRow, 11, 1, 2).setValues([['cancelled', reason || 'Pesanan dibatalkan']]);
    SpreadsheetApp.flush();
    return { status: 'cancelled', id: trxId };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Edit Transaksi & Otomatis Sesuaikan Selisih Stok Produk
 */
function updateTransaction(updatedTrx) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet();
    const trxSheet = ss.getSheetByName(SHEETS.TRANSAKSI);
    const prodSheet = ss.getSheetByName(SHEETS.PRODUK);
    const lastRow = trxSheet.getLastRow();
    if (lastRow <= 1) throw new Error('Data transaksi kosong.');

    ensureTransactionStatusColumns_(trxSheet);

    const ids = trxSheet.getRange(2, 1, lastRow - 1, 1).getValues().flat().map(String);
    const rowIndex = ids.indexOf(String(updatedTrx.id));
    if (rowIndex === -1) throw new Error('Transaksi tidak ditemukan: ' + updatedTrx.id);

    const targetRow = rowIndex + 2;
    const oldItemsJson = trxSheet.getRange(targetRow, 4).getValue();
    let oldItems = [];
    try { oldItems = JSON.parse(oldItemsJson); } catch (e) { oldItems = []; }

    if (String(trxSheet.getRange(targetRow, 11).getValue()) === 'cancelled' && updatedTrx.status !== 'cancelled') {
      throw new Error('Transaksi ini sudah dibatalkan. Sinkronkan data dulu.');
    }

    const newItems = normalizeTransactionItems_(updatedTrx.items || []);

    // Sesuaikan stok di sheet Produk (kembalikan stok lama, lalu kurangi stok baru)
    const lastProdRow = prodSheet.getLastRow();
    if (lastProdRow > 1) {
      const prodRange = prodSheet.getRange(2, 1, lastProdRow - 1, 6);
      const prodValues = prodRange.getValues();

      oldItems.forEach(item => {
        const prodId = item.product ? item.product.id : item.id;
        const qtyOld = Number(item.qty) || 0;
        for (let i = 0; i < prodValues.length; i++) {
          if (String(prodValues[i][0]) === String(prodId)) {
            prodValues[i][5] = (Number(prodValues[i][5]) || 0) + qtyOld;
            break;
          }
        }
      });

      newItems.forEach(item => {
        const prodId = item.product ? item.product.id : item.id;
        const qtyNew = Number(item.qty) || 0;
        for (let i = 0; i < prodValues.length; i++) {
          if (String(prodValues[i][0]) === String(prodId)) {
            prodValues[i][5] = Math.max(0, (Number(prodValues[i][5]) || 0) - qtyNew);
            break;
          }
        }
      });

      const updatedStocks = prodValues.map(row => [row[5]]);
      prodSheet.getRange(2, 6, updatedStocks.length, 1).setValues(updatedStocks);
    }

    // Perbarui baris transaksi
    const existingDiscountLabel = trxSheet.getLastColumn() >= 13
      ? String(trxSheet.getRange(targetRow, 13).getValue() || '')
      : '';
    const existingCustomerName = trxSheet.getLastColumn() >= 14
      ? String(trxSheet.getRange(targetRow, 14).getValue() || '')
      : '';
    const existingSeatLocation = trxSheet.getLastColumn() >= 15
      ? String(trxSheet.getRange(targetRow, 15).getValue() || '')
      : '';
    const nextDiscount = Number(updatedTrx.discount) || 0;
    const nextDiscountLabel = nextDiscount <= 0
      ? ''
      : (updatedTrx.discountLabel !== undefined ? String(updatedTrx.discountLabel || '') : existingDiscountLabel);
    const nextCustomerName = updatedTrx.customerName !== undefined
      ? String(updatedTrx.customerName || '')
      : existingCustomerName;
    const nextSeatLocation = updatedTrx.seatLocation !== undefined
      ? String(updatedTrx.seatLocation || '')
      : existingSeatLocation;

    // Tanggal uang diterima: dicatat saat bon dilunasi
    const oldStatus = String(trxSheet.getRange(targetRow, 11).getValue());
    const oldPaidAt = String(trxSheet.getRange(targetRow, 16).getValue() || '');
    const paidAt = String(updatedTrx.status || 'completed') !== 'completed'
      ? ''
      : (oldPaidAt || String(updatedTrx.paidAt || (oldStatus === 'unpaid' ? new Date().toISOString() : '')));
    trxSheet.getRange(targetRow, 16).setNumberFormat('@').setValue(paidAt);

    trxSheet.getRange(targetRow, 11, 1, 5).setNumberFormat('@');
    trxSheet.getRange(targetRow, 4, 1, 12).setValues([[
      JSON.stringify(newItems),
      Number(updatedTrx.subtotal) || 0,
      nextDiscount,
      Number(updatedTrx.total) || 0,
      String(updatedTrx.method || 'Cash'),
      Number(updatedTrx.cash) || 0,
      Number(updatedTrx.change) || 0,
      String(updatedTrx.status || 'completed'),
      String(updatedTrx.cancelReason || ''),
      nextDiscountLabel,
      nextCustomerName,
      nextSeatLocation
    ]]);
    trxSheet.getRange(targetRow, 5, 1, 3).setNumberFormat('#,##0');
    trxSheet.getRange(targetRow, 9, 1, 2).setNumberFormat('#,##0');

    SpreadsheetApp.flush();
    return { status: 'updated', id: updatedTrx.id };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Tambah Pengeluaran Operasional
 */
function addExpense(exp) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = getSpreadsheet();
    let sheet = ss.getSheetByName(SHEETS.PENGELUARAN);
    if (!sheet) {
      sheet = ss.insertSheet(SHEETS.PENGELUARAN);
      sheet.getRange(1, 1, 1, 5).setValues([['ID', 'Tanggal', 'Keterangan', 'Kategori', 'Nominal']]);
    }
    if (idExists_(sheet, exp.id)) return { status: 'created', id: exp.id };
    const nextRow = sheet.getLastRow() + 1;
    sheet.getRange(nextRow, 1, 1, 4).setNumberFormat('@');
    sheet.getRange(nextRow, 1, 1, 5).setValues([[
      String(exp.id || ('E' + Date.now())),
      String(exp.date),
      String(exp.desc),
      String(exp.category),
      Number(exp.amount) || 0
    ]]);
    sheet.getRange(nextRow, 5).setNumberFormat('#,##0');
    SpreadsheetApp.flush();
    return { status: 'created', id: exp.id };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Hapus Pengeluaran berdasarkan ID
 */
function deleteExpense(expId) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.PENGELUARAN);
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { status: 'not_found' };

    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat().map(String);
    const rowIndex = ids.indexOf(String(expId));
    if (rowIndex > -1) {
      sheet.deleteRow(rowIndex + 2);
      SpreadsheetApp.flush();
      return { status: 'deleted', id: expId };
    }
    return { status: 'not_found' };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Tambah Catatan Modal Cash Awal (Uang Kembalian)
 */
function addCashModal(mc) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = getSpreadsheet();
    const sheet = ensureCashModalSheet_(ss);
    if (idExists_(sheet, mc.id)) return { status: 'created', id: mc.id };
    const nextRow = sheet.getLastRow() + 1;
    sheet.getRange(nextRow, 1, 1, 4).setNumberFormat('@');
    sheet.getRange(nextRow, 1, 1, 5).setValues([[
      String(mc.id || ('MC' + Date.now())),
      String(mc.date),
      String(mc.desc || 'Modal Cash Awal'),
      String(mc.cashier || 'Kasir'),
      Number(mc.amount) || 0
    ]]);
    sheet.getRange(nextRow, 5).setNumberFormat('#,##0');
    SpreadsheetApp.flush();
    return { status: 'created', id: mc.id };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Hapus Catatan Modal Cash berdasarkan ID
 */
function deleteCashModal(modalId) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.MODAL_CASH);
    if (!sheet) return { status: 'not_found' };
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { status: 'not_found' };

    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat().map(String);
    const rowIndex = ids.indexOf(String(modalId));
    if (rowIndex > -1) {
      sheet.deleteRow(rowIndex + 2);
      SpreadsheetApp.flush();
      return { status: 'deleted', id: modalId };
    }
    return { status: 'not_found' };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Simpan Pengaturan Toko (shopName, shopLogo, shopAddress, shopPhone, dll.)
 */
function saveSettings(settingsObj) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (settingsObj.shopLogo && String(settingsObj.shopLogo).length > 49500) {
      throw new Error('Ukuran logo terlalu besar untuk sel Google Sheets. Gunakan gambar yang lebih kecil.');
    }

    const ss = getSpreadsheet();
    let sheet = ss.getSheetByName(SHEETS.PENGATURAN);
    if (!sheet) {
      sheet = ss.insertSheet(SHEETS.PENGATURAN);
      sheet.getRange(1, 1, 1, 2).setValues([['Kunci', 'Nilai']]);
    }
    const lastRow = sheet.getLastRow();
    const existingKeys = lastRow > 1
      ? sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat().map(String)
      : [];

    Object.keys(settingsObj).forEach(key => {
      const val = settingsObj[key] !== null && settingsObj[key] !== undefined ? String(settingsObj[key]) : '';
      const idx = existingKeys.indexOf(String(key));
      if (idx > -1) {
        sheet.getRange(idx + 2, 2).setNumberFormat('@').setValue(val);
      } else {
        const nextRow = sheet.getLastRow() + 1;
        sheet.getRange(nextRow, 1, 1, 2).setNumberFormat('@').setValues([[String(key), val]]);
        existingKeys.push(String(key));
      }
    });

    SpreadsheetApp.flush();
    return { status: 'saved' };
  } finally {
    lock.releaseLock();
  }
}
