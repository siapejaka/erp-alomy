// GOS-001: CORE ARCHITECTURE - SPREADSHEET CONNECTION
const SPREADSHEET_ID = '1x39gw0ZdLzIyTqfu7XGcCvHD6zO3Q_edJKBfwYUePvk';

// GOS-002: DOGET RULE
function doGet(e) {
  // Pastikan database terinisialisasi dengan benar saat aplikasi diakses pertama kali
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    if (!ss.getSheetByName('Customers') || !ss.getSheetByName('Transactions') || !ss.getSheetByName('ContentPlanner')) {
      setupDatabase();
    }
  } catch (err) {
    Logger.log('Inisialisasi database otomatis gagal: ' + err.toString());
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Sistem Manajemen Transaksi & Pelanggan')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// GOS-003: SPREADSHEET SETUP
function setupDatabase() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  
  // 1. Setup Tab 'Products' (Dengan 1 Harga Jual, 9 Tier Harga Modal, dan Masa Konsumsi)
  let productsSheet = ss.getSheetByName('Products');
  const productHeaders = [
    'Product ID', 'Product Name', 'Selling Price', 
    'Tier 1 Cost', 'Tier 2 Cost', 'Tier 3 Cost', 'Tier 4 Cost', 'Tier 5 Cost', 
    'Tier 6 Cost', 'Tier 7 Cost', 'Tier 8 Cost', 'Tier 9 Cost', 
    'Consumption Period Days', 'Created Date'
  ];
  if (!productsSheet) {
    productsSheet = ss.insertSheet('Products');
  }
  productsSheet.getRange(1, 1, 1, productHeaders.length).setValues([productHeaders]);
  // Data demo produk jika kosong
  if (productsSheet.getLastRow() <= 1) {
    const demoProducts = [
      ['PROD-001', 'Suplemen Vitamin C Gold', 150000, 90000, 88000, 86000, 84000, 82000, 80000, 78000, 76000, 74000, 30, new Date()],
      ['PROD-002', 'Kapsul Omega 3 Premium', 220000, 140000, 137000, 134000, 131000, 128000, 125000, 122000, 119000, 115000, 45, new Date()]
    ];
    productsSheet.getRange(2, 1, demoProducts.length, demoProducts[0].length).setValues(demoProducts);
  }

  // 2. Setup Tab 'SystemSettings'
  let settingsSheet = ss.getSheetByName('SystemSettings');
  const settingHeaders = ['Setting Key', 'Setting Value'];
  if (!settingsSheet) {
    settingsSheet = ss.insertSheet('SystemSettings');
  }
  settingsSheet.getRange(1, 1, 1, settingHeaders.length).setValues([settingHeaders]);
  // Set default global cost tier ke 1 jika belum ada
  if (settingsSheet.getLastRow() <= 1) {
    settingsSheet.appendRow(['active_cost_tier', '1']);
  }

  // 2b. Setup Tab 'Regions' (Provinsi, Kabupaten, Kecamatan, Kelurahan, Kode Pos, Ekspedisi & Ongkir)
  let regionsSheet = ss.getSheetByName('Regions');
  const regionHeaders = ['Region ID', 'Province', 'City', 'District', 'Village', 'Postal Code', 'Expeditions Json', 'Created Date'];
  if (!regionsSheet) {
    regionsSheet = ss.insertSheet('Regions');
  }
  regionsSheet.getRange(1, 1, 1, regionHeaders.length).setValues([regionHeaders]);
  // Data demo wilayah jika kosong
  if (regionsSheet.getLastRow() <= 1) {
    const demoRegions = [
      ['REG-001', 'DKI Jakarta', 'Jakarta Selatan', 'Cilandak', 'Cilandak Barat', '12430', JSON.stringify([{expedition: 'JNE', cost: 10000}, {expedition: 'J&T', cost: 9000}]), new Date()],
      ['REG-002', 'Jawa Barat', 'Bandung', 'Coblong', 'Dago', '40135', JSON.stringify([{expedition: 'JNE', cost: 15000}, {expedition: 'Sicepat', cost: 13000}]), new Date()]
    ];
    regionsSheet.getRange(2, 1, demoRegions.length, demoRegions[0].length).setValues(demoRegions);
  }

  // Setup Tab 'Customers'
  let customersSheet = ss.getSheetByName('Customers');
  const customerHeaders = ['Customer ID', 'Name', 'Email', 'Phone', 'Address', 'Notes', 'Created Date'];
  if (!customersSheet) {
    customersSheet = ss.insertSheet('Customers');
  }
  customersSheet.getRange(1, 1, 1, customerHeaders.length).setValues([customerHeaders]);
  if (customersSheet.getLastRow() <= 1) {
    const demoCustomers = [
      ['CUS-001', 'Budi Santoso', 'budi.s@example.com', '081234567890', 'Jl. Merdeka No.1', 'Pelanggan reguler', new Date()],
      ['CUS-002', 'Siti Aminah', 'siti.a@example.com', '085678901234', 'Jl. Pahlawan No.5', 'Potensial lead', new Date()],
      ['CUS-003', 'Joko Susanto', 'joko.s@example.com', '087890123456', 'Jl. Cendrawasih No.10', '', new Date()]
    ];
    customersSheet.getRange(2, 1, demoCustomers.length, demoCustomers[0].length).setValues(demoCustomers);
  }

  // 3. Setup Tab 'Transactions'
  let transactionsSheet = ss.getSheetByName('Transactions');
  // Perbarui header untuk menyertakan detail pengiriman lengkap, Resi, Status, dan Bukti Transfer
  const transactionHeaders = [
    'Transaction ID', 'Invoice No', 'Date', 'Customer ID', 'Customer Name', 
    'Customer Phone', 'Address', 'Wilayah', 'Product Amount', 'Shipping Cost', 
    'Total Amount', 'Payment Method', 'Ekspedisi', 'Resi', 'Status', 'Notes', 'Staff Name', 'Bukti Transfer'
  ];
  if (!transactionsSheet) {
    transactionsSheet = ss.insertSheet('Transactions');
  }
  // Selalu timpa header agar perubahan skema langsung aktif
  transactionsSheet.getRange(1, 1, 1, transactionHeaders.length).setValues([transactionHeaders]);

  // 4. Setup Tab 'TransactionItems' (untuk rincian transaksi)
  let itemsSheet = ss.getSheetByName('TransactionItems');
  const itemHeaders = ['Item ID', 'Transaction ID', 'Description', 'Quantity', 'Unit Price', 'Subtotal'];
  if (!itemsSheet) {
    itemsSheet = ss.insertSheet('TransactionItems');
  }
  itemsSheet.getRange(1, 1, 1, itemHeaders.length).setValues([itemHeaders]);

  // 5. Setup Tab 'ContentPlanner'
  let contentSheet = ss.getSheetByName('ContentPlanner');
  const contentHeaders = ['Content ID', 'Title', 'Type', 'Platform', 'Status', 'Schedule Date', 'Brief', 'Media Link', 'Creator', 'Created Date'];
  if (!contentSheet) {
    contentSheet = ss.insertSheet('ContentPlanner');
  }
  contentSheet.getRange(1, 1, 1, contentHeaders.length).setValues([contentHeaders]);

  // 6. Setup Tab 'ProductKnowledge'
  let knowledgeSheet = ss.getSheetByName('ProductKnowledge');
  const knowledgeHeaders = ['Knowledge ID', 'Product ID', 'Product Name', 'Ingredients', 'Benefits', 'Usage Instructions', 'FAQ', 'Created Date'];
  if (!knowledgeSheet) {
    knowledgeSheet = ss.insertSheet('ProductKnowledge');
  }
  knowledgeSheet.getRange(1, 1, 1, knowledgeHeaders.length).setValues([knowledgeHeaders]);

  // 7. Setup Tab 'DigitalAssets'
  let assetsSheet = ss.getSheetByName('DigitalAssets');
  const assetHeaders = ['Asset ID', 'Asset Name', 'Product ID', 'Product Name', 'Tags', 'Drive Link', 'Created Date'];
  if (!assetsSheet) {
    assetsSheet = ss.insertSheet('DigitalAssets');
  }
  assetsSheet.getRange(1, 1, 1, assetHeaders.length).setValues([assetHeaders]);

  // 8. Setup Tab 'InternalNotes'
  let notesSheet = ss.getSheetByName('InternalNotes');
  const noteHeaders = ['Note ID', 'Title', 'Content', 'Visibility', 'Author', 'Created Date'];
  if (!notesSheet) {
    notesSheet = ss.insertSheet('InternalNotes');
  }
  notesSheet.getRange(1, 1, 1, noteHeaders.length).setValues([noteHeaders]);

  // 9. Setup Tab 'WATemplates'
  let waSheet = ss.getSheetByName('WATemplates');
  const waHeaders = ['Template ID', 'Template Name', 'Category', 'Product ID', 'Product Name', 'Bubbles Json', 'Created Date'];
  if (!waSheet) {
    waSheet = ss.insertSheet('WATemplates');
  }
  waSheet.getRange(1, 1, 1, waHeaders.length).setValues([waHeaders]);

  // 10. Setup Tab 'AdSpends' (Kelola Iklan)
  let adSpendsSheet = ss.getSheetByName('AdSpends');
  const adSpendHeaders = ['Ad Spend ID', 'Date', 'Platform', 'Spend Amount', 'Chat Count', 'Created Date'];
  if (!adSpendsSheet) {
    adSpendsSheet = ss.insertSheet('AdSpends');
  }
  adSpendsSheet.getRange(1, 1, 1, adSpendHeaders.length).setValues([adSpendHeaders]);
}

// GOS-004: SPREADSHEET SERIALIZER PATTERN
function serializeForClient(value) {
  if (value instanceof Date) {
    return value.toISOString();
  }
  if (Array.isArray(value)) {
    return value.map(function(item) { return serializeForClient(item); });
  }
  if (typeof value === 'object' && value !== null) {
    const serialized = {};
    for (const key in value) {
      if (value.hasOwnProperty(key)) {
        serialized[key] = serializeForClient(value[key]);
      }
    }
    return serialized;
  }
  return value;
}

// Helper untuk membaca baris data dari sheet dan merubahnya ke Array Objek terstruktur
function readSheetData(sheetName) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];
  
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const data = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  
  const result = [];
  for (let i = 0; i < data.length; i++) {
    const rowObj = {};
    for (let j = 0; j < headers.length; j++) {
      const key = headers[j].toString().toLowerCase().replace(/\s+/g, '_');
      rowObj[key] = serializeForClient(data[i][j]);
    }
    result.push(rowObj);
  }
  return result;
}

// Endpoint Simpan Transaksi Penjualan
function createTransaction(transactionData) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const transactionsSheet = ss.getSheetByName('Transactions');
    const itemsSheet = ss.getSheetByName('TransactionItems');
    
    // 1. Buat Data Header Transaksi
    const txId = 'TX-' + Utilities.getUuid().substring(0, 8).toUpperCase();
    const invoicePrefix = 'INV-' + Utilities.formatDate(new Date(), 'GMT+7', 'yyyyMMdd') + '-';
    const nextInvoiceNum = transactionsSheet.getLastRow(); // Ambil baris terakhir untuk penomoran
    const invoiceNo = invoicePrefix + ('0000' + nextInvoiceNum).slice(-4);
    
    const timestamp = new Date().toISOString();
    
    transactionsSheet.appendRow([
      txId,
      invoiceNo,
      timestamp,
      transactionData.customer_id || 'GUEST',
      transactionData.customer_name,
      transactionData.customer_phone,
      transactionData.address,
      transactionData.wilayah,
      Number(transactionData.productAmount),
      Number(transactionData.shippingCost),
      Number(transactionData.totalAmount),
      transactionData.paymentMethod,
      transactionData.ekspedisi,
      '', // Resi (Default Kosong)
      'Diproses', // Status (Default Diproses)
      transactionData.notes,
      transactionData.staffName,
      '' // Bukti Transfer (Default Kosong)
    ]);
    
    // 2. Buat Rincian Transaksi (TransactionItems) jika ada
    if (transactionData.items && transactionData.items.length > 0) {
      for (let i = 0; i < transactionData.items.length; i++) {
        const item = transactionData.items[i];
        const itemId = 'TXI-' + Utilities.getUuid().substring(0, 8).toUpperCase();
        itemsSheet.appendRow([
          itemId,
          txId,
          item.description,
          Number(item.quantity),
          Number(item.unitPrice),
          Number(item.quantity) * Number(item.unitPrice)
        ]);
      }
    }
    
    // Jika ini adalah pelanggan baru/guest dan user mengisi nama & telepon, otomatis simpan ke Customers jika belum ada
    if (transactionData.customer_phone) {
      const customersSheet = ss.getSheetByName('Customers');
      const lastCustRow = customersSheet.getLastRow();
      let exists = false;
      if (lastCustRow > 1) {
        const phones = customersSheet.getRange(2, 4, lastCustRow - 1, 1).getValues().map(function(r) { return r[0].toString(); });
        if (phones.indexOf(transactionData.customer_phone.toString()) !== -1) {
          exists = true;
        }
      }
      if (!exists && transactionData.customer_name) {
        const nextCustId = 'CUS-' + (lastCustRow + 1);
        customersSheet.appendRow([
          nextCustId,
          transactionData.customer_name,
          '', // email kosong
          transactionData.customer_phone,
          transactionData.address,
          'Ditambahkan otomatis via Transaksi Baru',
          new Date()
        ]);
      }
    }
    
    return {
      ok: true,
      data: {
        invoiceNo: invoiceNo,
        transactionId: txId,
        date: timestamp,
        customerName: transactionData.customer_name,
        customerPhone: transactionData.customer_phone,
        address: transactionData.address,
        wilayah: transactionData.wilayah,
        productAmount: Number(transactionData.productAmount),
        shippingCost: Number(transactionData.shippingCost),
        totalAmount: Number(transactionData.totalAmount),
        paymentMethod: transactionData.paymentMethod,
        ekspedisi: transactionData.ekspedisi,
        notes: transactionData.notes,
        staffName: transactionData.staffName,
        items: transactionData.items
      }
    };
    
  } catch (error) {
    return { ok: false, message: 'Transaksi gagal diproses: ' + error.message };
  }
}

// Endpoint Unggah Bukti Transfer ke Google Drive & Catat ke Database
function uploadTransferProof(txId, base64Data, mimeType) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Transactions');
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { ok: false, message: 'Data transaksi kosong.' };
    
    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues().map(function(row) { return row[0].toString(); });
    const index = ids.indexOf(txId);
    if (index === -1) return { ok: false, message: 'Transaksi tidak ditemukan.' };
    
    const rowNum = index + 2;
    
    // Decode base64 dan simpan file di Drive
    const decoded = Utilities.base64Decode(base64Data);
    const blob = Utilities.newBlob(decoded, mimeType, 'bukti_transfer_' + txId);
    const file = DriveApp.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const fileUrl = file.getUrl();
    
    // Kolom ke-18 adalah Bukti Transfer
    sheet.getRange(rowNum, 18).setValue(fileUrl);
    
    return { ok: true, url: fileUrl };
  } catch (error) {
    return { ok: false, message: 'Gagal mengunggah bukti transfer: ' + error.message };
  }
}

// Endpoint Update Status dan Resi Transaksi
function updateTransactionStatusAndResi(txId, status, resi) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Transactions');
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { ok: false, message: 'Data transaksi masih kosong.' };
    
    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues().map(function(row) { return row[0].toString(); });
    const index = ids.indexOf(txId);
    if (index !== -1) {
      const rowNum = index + 2; // +2 karena header dan index 0-based
      // Resi berada di kolom ke-14, Status di kolom ke-15
      sheet.getRange(rowNum, 14).setValue(resi || '');
      sheet.getRange(rowNum, 15).setValue(status || 'Diproses');
      return { ok: true, message: 'Status & Resi berhasil diperbarui!' };
    }
    return { ok: false, message: 'Transaksi tidak ditemukan.' };
  } catch (error) {
    return { ok: false, message: 'Gagal memperbarui transaksi: ' + error.message };
  }
}

// Endpoint Ambil Riwayat Transaksi + Detail Barang
function getTransactionHistory() {
  try {
    const transactions = readSheetData('Transactions');
    const items = readSheetData('TransactionItems');
    
    // Gabungkan agar mempermudah frontend mencari rincian item per transaksi
    for (let i = 0; i < transactions.length; i++) {
      const tx = transactions[i];
      tx.items = items.filter(function(item) {
        return item.transaction_id === tx.transaction_id;
      });
    }
    
    // Sortir transaksi terbaru di bagian paling atas
    transactions.sort(function(a, b) {
      return new Date(b.date) - new Date(a.date);
    });
    
    return { ok: true, data: transactions };
  } catch (error) {
    return { ok: false, message: 'Gagal mengambil riwayat transaksi: ' + error.message };
  }
}

// Endpoint Laporan Dashboard Ringkas
function getDashboardMetrics() {
  try {
    const transactions = readSheetData('Transactions');
    const customers = readSheetData('Customers'); // Ambil data pelanggan juga
    
    const now = new Date();
    const todayStr = Utilities.formatDate(now, 'GMT+7', 'yyyy-MM-dd'); // Format YYYY-MM-DD
    const monthStr = Utilities.formatDate(now, 'GMT+7', 'yyyy-MM');  // Format YYYY-MM
    
    let salesToday = 0;
    let salesMonth = 0;
    let trxCountToday = 0;
    
    for (let i = 0; i < transactions.length; i++) {
      const tx = transactions[i];
      const txDateStr = tx.date.substring(0, 10); // Asumsi ISO string
      const txMonthStr = tx.date.substring(0, 7); // Asumsi ISO string
      const amount = Number(tx.total_amount);
      
      if (txDateStr === todayStr) {
        salesToday += amount;
        trxCountToday++;
      }
      if (txMonthStr === monthStr) {
        salesMonth += amount;
      }
    }
    
    // Pelanggan Baru Bulan Ini
    let newCustomersMonth = 0;
    for (let i = 0; i < customers.length; i++) {
      const cust = customers[i];
      const createdDateStr = cust.created_date.substring(0, 7); // Asumsi ISO string
      if (createdDateStr === monthStr) {
        newCustomersMonth++;
      }
    }
    
    return {
      ok: true,
      data: {
        salesToday: salesToday,
        salesMonth: salesMonth,
        trxCountToday: trxCountToday,
        totalCustomers: customers.length,
        newCustomersMonth: newCustomersMonth
      }
    };
  } catch (error) {
    return { ok: false, message: 'Gagal mengambil laporan dashboard: ' + error.message };
  }
}

// --- FUNGSI CUSTOMER ---

// Endpoint Ambil Data Pelanggan
function getCustomers() {
  try {
    const customers = readSheetData('Customers');
    return { ok: true, data: customers };
  } catch (error) {
    return { ok: false, message: 'Gagal mengambil data pelanggan: ' + error.message };
  }
}

// Endpoint Tambah / Edit Pelanggan
function saveCustomer(customerData) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Customers');
    const lastRow = sheet.getLastRow();
    
    const id = customerData.customer_id;
    const name = customerData.name;
    const email = customerData.email;
    const phone = customerData.phone;
    const address = customerData.address;
    const notes = customerData.notes;
    
    if (id) {
      // Edit mode
      const ids = sheet.getRange(1, 1, lastRow, 1).getValues().map(function(row) { return row[0].toString(); });
      const index = ids.indexOf(id);
      if (index !== -1) {
        const rowNum = index + 1;
        sheet.getRange(rowNum, 2, 1, 5).setValues([[name, email, phone, address, notes]]);
        return { ok: true, message: 'Data pelanggan berhasil diperbarui!' };
      } else {
        return { ok: false, message: 'Pelanggan tidak ditemukan.' };
      }
    } else {
      // Add mode
      const nextId = 'CUS-' + (lastRow + 1); // Penomoran ID pelanggan dinamis
      sheet.appendRow([nextId, name, email, phone, address, notes, new Date()]);
      return { ok: true, message: 'Pelanggan baru berhasil ditambahkan!' };
    }
  } catch (error) {
    return { ok: false, message: 'Gagal menyimpan pelanggan: ' + error.message };
  }
}

// Endpoint Delete Pelanggan
function deleteCustomer(customerId) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Customers');
    const lastRow = sheet.getLastRow();
    const ids = sheet.getRange(1, 1, lastRow, 1).getValues().map(function(row) { return row[0].toString(); });
    const index = ids.indexOf(customerId);
    
    if (index !== -1) {
      sheet.deleteRow(index + 1);
      return { ok: true, message: 'Pelanggan berhasil dihapus.' };
    }
    return { ok: false, message: 'Pelanggan tidak ditemukan.' };
  } catch (error) {
    return { ok: false, message: 'Gagal menghapus pelanggan: ' + error.message };
  }
}

// --- FUNGSI CONTENT PLANNER ---

// Endpoint Ambil Data Content Planner
function getContentPlanner() {
  try {
    const content = readSheetData('ContentPlanner');
    return { ok: true, data: content };
  } catch (error) {
    return { ok: false, message: 'Gagal mengambil data content planner: ' + error.message };
  }
}

// Endpoint Tambah / Edit Konten Planner
function saveContentPlanner(contentData) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('ContentPlanner');
    const lastRow = sheet.getLastRow();
    
    const id = contentData.content_id;
    const title = contentData.title;
    const type = contentData.type;
    const platform = contentData.platform;
    const status = contentData.status;
    const scheduleDate = contentData.schedule_date; // dikirim sebagai string YYYY-MM-DD
    const brief = contentData.brief;
    const mediaLink = contentData.media_link;
    const creator = contentData.creator;
    
    if (id) {
      // Edit mode
      const ids = sheet.getRange(1, 1, lastRow, 1).getValues().map(function(row) { return row[0].toString(); });
      const index = ids.indexOf(id);
      if (index !== -1) {
        const rowNum = index + 1;
        sheet.getRange(rowNum, 2, 1, 8).setValues([[title, type, platform, status, scheduleDate, brief, mediaLink, creator]]);
        return { ok: true, message: 'Konten berhasil diperbarui!' };
      } else {
        return { ok: false, message: 'Konten tidak ditemukan.' };
      }
    } else {
      // Add mode
      const nextId = 'CPL-' + Utilities.getUuid().substring(0, 5).toUpperCase();
      sheet.appendRow([nextId, title, type, platform, status, scheduleDate, brief, mediaLink, creator, new Date()]);
      return { ok: true, message: 'Rencana konten baru berhasil ditambahkan!' };
    }
  } catch (error) {
    return { ok: false, message: 'Gagal menyimpan konten: ' + error.message };
  }
}

// Endpoint Hapus Konten Planner
function deleteContentPlanner(contentId) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('ContentPlanner');
    const lastRow = sheet.getLastRow();
    const ids = sheet.getRange(1, 1, lastRow, 1).getValues().map(function(row) { return row[0].toString(); });
    const index = ids.indexOf(contentId);
    
    if (index !== -1) {
      sheet.deleteRow(index + 1);
      return { ok: true, message: 'Konten berhasil dihapus.' };
    }
    return { ok: false, message: 'Konten tidak ditemukan.' };
  } catch (error) {
    return { ok: false, message: 'Gagal menghapus konten: ' + error.message };
  }
}

// --- FUNGSI PRODUK ---

// Endpoint Ambil Data Produk
function getProducts() {
  try {
    const products = readSheetData('Products');
    return { ok: true, data: products };
  } catch (error) {
    return { ok: false, message: 'Gagal mengambil data produk: ' + error.message };
  }
}

// Endpoint Tambah / Edit Produk
function saveProduct(productData) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Products');
    const lastRow = sheet.getLastRow();
    
    const id = productData.product_id;
    const name = productData.product_name;
    const sellingPrice = Number(productData.selling_price);
    const t1 = Number(productData.tier_1_cost);
    const t2 = Number(productData.tier_2_cost);
    const t3 = Number(productData.tier_3_cost);
    const t4 = Number(productData.tier_4_cost);
    const t5 = Number(productData.tier_5_cost);
    const t6 = Number(productData.tier_6_cost);
    const t7 = Number(productData.tier_7_cost);
    const t8 = Number(productData.tier_8_cost);
    const t9 = Number(productData.tier_9_cost);
    const period = Number(productData.consumption_period_days);
    
    if (id) {
      // Edit mode
      const ids = sheet.getRange(1, 1, lastRow, 1).getValues().map(function(row) { return row[0].toString(); });
      const index = ids.indexOf(id);
      if (index !== -1) {
        const rowNum = index + 1;
        sheet.getRange(rowNum, 2, 1, 12).setValues([[name, sellingPrice, t1, t2, t3, t4, t5, t6, t7, t8, t9, period]]);
        return { ok: true, message: 'Data produk berhasil diperbarui!' };
      } else {
        return { ok: false, message: 'Produk tidak ditemukan.' };
      }
    } else {
      // Add mode
      const nextId = 'PROD-' + Utilities.getUuid().substring(0, 5).toUpperCase();
      sheet.appendRow([nextId, name, sellingPrice, t1, t2, t3, t4, t5, t6, t7, t8, t9, period, new Date()]);
      return { ok: true, message: 'Produk baru berhasil ditambahkan!' };
    }
  } catch (error) {
    return { ok: false, message: 'Gagal menyimpan produk: ' + error.message };
  }
}

// Endpoint Hapus Produk
function deleteProduct(productId) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Products');
    const lastRow = sheet.getLastRow();
    const ids = sheet.getRange(1, 1, lastRow, 1).getValues().map(function(row) { return row[0].toString(); });
    const index = ids.indexOf(productId);
    
    if (index !== -1) {
      sheet.deleteRow(index + 1);
      return { ok: true, message: 'Produk berhasil dihapus.' };
    }
    return { ok: false, message: 'Produk tidak ditemukan.' };
  } catch (error) {
    return { ok: false, message: 'Gagal menghapus produk: ' + error.message };
  }
}

// --- FUNGSI PRODUCT KNOWLEDGE (E-KATALOG) ---

function getProductKnowledge() {
  try {
    const knowledge = readSheetData('ProductKnowledge');
    return { ok: true, data: knowledge };
  } catch (error) {
    return { ok: false, message: 'Gagal mengambil data edukasi produk: ' + error.message };
  }
}

function saveProductKnowledge(knowledgeData) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('ProductKnowledge');
    const lastRow = sheet.getLastRow();
    
    const id = knowledgeData.knowledge_id;
    const productId = knowledgeData.product_id;
    const productName = knowledgeData.product_name;
    const ingredients = knowledgeData.ingredients;
    const benefits = knowledgeData.benefits;
    const usageInstructions = knowledgeData.usage_instructions;
    const faq = knowledgeData.faq;
    
    if (id) {
      // Edit mode
      const ids = sheet.getRange(1, 1, lastRow, 1).getValues().map(function(row) { return row[0].toString(); });
      const index = ids.indexOf(id);
      if (index !== -1) {
        const rowNum = index + 1;
        sheet.getRange(rowNum, 2, 1, 6).setValues([[productId, productName, ingredients, benefits, usageInstructions, faq]]);
        return { ok: true, message: 'Data edukasi produk berhasil diperbarui!' };
      } else {
        return { ok: false, message: 'Data edukasi tidak ditemukan.' };
      }
    } else {
      // Add mode
      const nextId = 'PKN-' + Utilities.getUuid().substring(0, 5).toUpperCase();
      sheet.appendRow([nextId, productId, productName, ingredients, benefits, usageInstructions, faq, new Date()]);
      return { ok: true, message: 'Data edukasi produk baru berhasil ditambahkan!' };
    }
  } catch (error) {
    return { ok: false, message: 'Gagal menyimpan edukasi produk: ' + error.message };
  }
}

// --- FUNGSI DIGITAL ASSETS ---

function getDigitalAssets() {
  try {
    const assets = readSheetData('DigitalAssets');
    return { ok: true, data: assets };
  } catch (error) {
    return { ok: false, message: 'Gagal mengambil data aset digital: ' + error.message };
  }
}

function saveDigitalAsset(assetData, fileBase64, fileName, fileMime) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('DigitalAssets');
    const lastRow = sheet.getLastRow();
    
    let driveLink = assetData.drive_link || '';
    
    // Upload file ke Drive jika ada file yang dipilih
    if (fileBase64 && fileMime) {
      const decoded = Utilities.base64Decode(fileBase64);
      const blob = Utilities.newBlob(decoded, fileMime, fileName || 'asset_file');
      const file = DriveApp.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      driveLink = file.getUrl();
    }
    
    const id = assetData.asset_id;
    const name = assetData.asset_name;
    const productId = assetData.product_id;
    const productName = assetData.product_name;
    const tags = assetData.tags;
    
    if (id) {
      const ids = sheet.getRange(1, 1, lastRow, 1).getValues().map(function(row) { return row[0].toString(); });
      const index = ids.indexOf(id);
      if (index !== -1) {
        const rowNum = index + 1;
        sheet.getRange(rowNum, 2, 1, 5).setValues([[name, productId, productName, tags, driveLink]]);
        return { ok: true, message: 'Aset digital berhasil diperbarui!' };
      }
      return { ok: false, message: 'Aset tidak ditemukan.' };
    } else {
      const nextId = 'AST-' + Utilities.getUuid().substring(0, 5).toUpperCase();
      sheet.appendRow([nextId, name, productId, productName, tags, driveLink, new Date()]);
      return { ok: true, message: 'Aset digital baru berhasil ditambahkan!' };
    }
  } catch (error) {
    return { ok: false, message: 'Gagal menyimpan aset: ' + error.message };
  }
}

function deleteDigitalAsset(assetId) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('DigitalAssets');
    const lastRow = sheet.getLastRow();
    const ids = sheet.getRange(1, 1, lastRow, 1).getValues().map(function(row) { return row[0].toString(); });
    const index = ids.indexOf(assetId);
    if (index !== -1) {
      sheet.deleteRow(index + 1);
      return { ok: true, message: 'Aset berhasil dihapus.' };
    }
    return { ok: false, message: 'Aset tidak ditemukan.' };
  } catch (error) {
    return { ok: false, message: 'Gagal menghapus aset: ' + error.message };
  }
}

// --- FUNGSI INTERNAL NOTES ---

function getInternalNotes() {
  try {
    const notes = readSheetData('InternalNotes');
    return { ok: true, data: notes };
  } catch (error) {
    return { ok: false, message: 'Gagal mengambil data catatan: ' + error.message };
  }
}

function saveInternalNote(noteData) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('InternalNotes');
    const lastRow = sheet.getLastRow();
    
    const id = noteData.note_id;
    const title = noteData.title;
    const content = noteData.content;
    const visibility = noteData.visibility; // 'Admin Only' atau 'Share with Team'
    const author = noteData.author;
    
    if (id) {
      const ids = sheet.getRange(1, 1, lastRow, 1).getValues().map(function(row) { return row[0].toString(); });
      const index = ids.indexOf(id);
      if (index !== -1) {
        const rowNum = index + 1;
        sheet.getRange(rowNum, 2, 1, 4).setValues([[title, content, visibility, author]]);
        return { ok: true, message: 'Catatan berhasil diperbarui!' };
      }
      return { ok: false, message: 'Catatan tidak ditemukan.' };
    } else {
      const nextId = 'NTE-' + Utilities.getUuid().substring(0, 5).toUpperCase();
      sheet.appendRow([nextId, title, content, visibility, author, new Date()]);
      return { ok: true, message: 'Catatan baru berhasil ditambahkan!' };
    }
  } catch (error) {
    return { ok: false, message: 'Gagal menyimpan catatan: ' + error.message };
  }
}

function deleteInternalNote(noteId) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('InternalNotes');
    const lastRow = sheet.getLastRow();
    const ids = sheet.getRange(1, 1, lastRow, 1).getValues().map(function(row) { return row[0].toString(); });
    const index = ids.indexOf(noteId);
    if (index !== -1) {
      sheet.deleteRow(index + 1);
      return { ok: true, message: 'Catatan berhasil dihapus.' };
    }
    return { ok: false, message: 'Catatan tidak ditemukan.' };
  } catch (error) {
    return { ok: false, message: 'Gagal menghapus catatan: ' + error.message };
  }
}

// --- FUNGSI TEMPLATE WHATSAPP ---

function getWATemplates() {
  try {
    const templates = readSheetData('WATemplates');
    for (let i = 0; i < templates.length; i++) {
      try {
        templates[i].bubbles = JSON.parse(templates[i].bubbles_json || '[]');
      } catch (e) {
        templates[i].bubbles = [''];
      }
    }
    return { ok: true, data: templates };
  } catch (error) {
    return { ok: false, message: 'Gagal mengambil template WhatsApp: ' + error.message };
  }
}

function saveWATemplate(templateData) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('WATemplates');
    const lastRow = sheet.getLastRow();
    
    const id = templateData.template_id;
    const name = templateData.template_name;
    const category = templateData.category;
    const productId = templateData.product_id;
    const productName = templateData.product_name;
    const bubblesJson = JSON.stringify(templateData.bubbles || []);
    
    if (id) {
      const ids = sheet.getRange(1, 1, lastRow, 1).getValues().map(function(row) { return row[0].toString(); });
      const index = ids.indexOf(id);
      if (index !== -1) {
        const rowNum = index + 1;
        sheet.getRange(rowNum, 2, 1, 5).setValues([[name, category, productId, productName, bubblesJson]]);
        return { ok: true, message: 'Template WhatsApp berhasil diperbarui!' };
      }
      return { ok: false, message: 'Template tidak ditemukan.' };
    } else {
      const nextId = 'WTP-' + Utilities.getUuid().substring(0, 5).toUpperCase();
      sheet.appendRow([nextId, name, category, productId, productName, bubblesJson, new Date()]);
      return { ok: true, message: 'Template WhatsApp baru berhasil ditambahkan!' };
    }
  } catch (error) {
    return { ok: false, message: 'Gagal menyimpan template: ' + error.message };
  }
}

function deleteWATemplate(templateId) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('WATemplates');
    const lastRow = sheet.getLastRow();
    const ids = sheet.getRange(1, 1, lastRow, 1).getValues().map(function(row) { return row[0].toString(); });
    const index = ids.indexOf(templateId);
    if (index !== -1) {
      sheet.deleteRow(index + 1);
      return { ok: true, message: 'Template berhasil dihapus.' };
    }
    return { ok: false, message: 'Template tidak ditemukan.' };
  } catch (error) {
    return { ok: false, message: 'Gagal menghapus template: ' + error.message };
  }
}

// --- FUNGSI AD SPEND (KELOLA IKLAN) ---

function getAdSpends() {
  try {
    const spends = readSheetData('AdSpends');
    // Sortir tanggal pengeluaran terbaru di atas
    spends.sort(function(a, b) {
      return new Date(b.date) - new Date(a.date);
    });
    return { ok: true, data: spends };
  } catch (error) {
    return { ok: false, message: 'Gagal mengambil data pengeluaran iklan: ' + error.message };
  }
}

function saveAdSpend(spendData) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('AdSpends');
    const lastRow = sheet.getLastRow();
    
    const id = spendData.ad_spend_id;
    const date = spendData.date; // format YYYY-MM-DD
    const platform = spendData.platform;
    const spendAmount = Number(spendData.spend_amount || 0);
    const chatCount = spendData.chat_count !== '' ? Number(spendData.chat_count) : '';
    
    if (id) {
      // Edit Mode
      const ids = sheet.getRange(1, 1, lastRow, 1).getValues().map(function(row) { return row[0].toString(); });
      const index = ids.indexOf(id);
      if (index !== -1) {
        const rowNum = index + 1;
        sheet.getRange(rowNum, 2, 1, 4).setValues([[date, platform, spendAmount, chatCount]]);
        return { ok: true, message: 'Data pengeluaran iklan berhasil diperbarui!' };
      }
      return { ok: false, message: 'Data tidak ditemukan.' };
    } else {
      // Add Mode
      const nextId = 'ADV-' + Utilities.getUuid().substring(0, 5).toUpperCase();
      sheet.appendRow([nextId, date, platform, spendAmount, chatCount, new Date()]);
      return { ok: true, message: 'Data pengeluaran iklan baru berhasil disimpan!' };
    }
  } catch (error) {
    return { ok: false, message: 'Gagal menyimpan data iklan: ' + error.message };
  }
}

function deleteAdSpend(id) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('AdSpends');
    const lastRow = sheet.getLastRow();
    const ids = sheet.getRange(1, 1, lastRow, 1).getValues().map(function(row) { return row[0].toString(); });
    const index = ids.indexOf(id);
    if (index !== -1) {
      sheet.deleteRow(index + 1);
      return { ok: true, message: 'Data iklan berhasil dihapus.' };
    }
    return { ok: false, message: 'Data tidak ditemukan.' };
  } catch (error) {
    return { ok: false, message: 'Gagal menghapus data iklan: ' + error.message };
  }
}

// --- FUNGSI SYSTEM SETTINGS (Untuk Tier Modal Global) ---

function getSystemSettings() {
  try {
    const settings = readSheetData('SystemSettings');
    const settingsMap = {};
    for (let i = 0; i < settings.length; i++) {
      settingsMap[settings[i].setting_key] = settings[i].setting_value;
    }
    return { ok: true, data: settingsMap };
  } catch (error) {
    return { ok: false, message: 'Gagal mengambil pengaturan sistem: ' + error.message };
  }
}

function saveSystemSetting(key, value) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('SystemSettings');
    const lastRow = sheet.getLastRow();
    
    if (lastRow > 1) {
      const keys = sheet.getRange(2, 1, lastRow - 1, 1).getValues().map(function(row) { return row[0].toString(); });
      const index = keys.indexOf(key);
      if (index !== -1) {
        sheet.getRange(index + 2, 2).setValue(value.toString());
        return { ok: true, message: 'Pengaturan berhasil disimpan!' };
      }
    }
    sheet.appendRow([key, value.toString()]);
    return { ok: true, message: 'Pengaturan baru berhasil ditambahkan!' };
  } catch (error) {
    return { ok: false, message: 'Gagal menyimpan pengaturan: ' + error.message };
  }
}

// --- FUNGSI WILAYAH & ONGKIR ---

// Endpoint Ambil Data Wilayah
function getRegions() {
  try {
    const regions = readSheetData('Regions');
    // Parse JSON string ekspedisi kembali ke objek untuk kemudahan client
    for (let i = 0; i < regions.length; i++) {
      try {
        regions[i].expeditions = JSON.parse(regions[i].expeditions_json || '[]');
      } catch (e) {
        regions[i].expeditions = [];
      }
    }
    return { ok: true, data: regions };
  } catch (error) {
    return { ok: false, message: 'Gagal mengambil data wilayah: ' + error.message };
  }
}

// Endpoint Tambah / Edit Wilayah
function saveRegion(regionData) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Regions');
    const lastRow = sheet.getLastRow();
    
    const id = regionData.region_id;
    const province = regionData.province;
    const city = regionData.city;
    const district = regionData.district;
    const village = regionData.village;
    const postalCode = regionData.postal_code;
    const expeditionsJson = JSON.stringify(regionData.expeditions || []);
    
    if (id) {
      // Edit mode
      const ids = sheet.getRange(1, 1, lastRow, 1).getValues().map(function(row) { return row[0].toString(); });
      const index = ids.indexOf(id);
      if (index !== -1) {
        const rowNum = index + 1;
        sheet.getRange(rowNum, 2, 1, 6).setValues([[province, city, district, village, postalCode, expeditionsJson]]);
        return { ok: true, message: 'Data wilayah & ongkir berhasil diperbarui!' };
      } else {
        return { ok: false, message: 'Wilayah tidak ditemukan.' };
      }
    } else {
      // Add mode
      const nextId = 'REG-' + Utilities.getUuid().substring(0, 5).toUpperCase();
      sheet.appendRow([nextId, province, city, district, village, postalCode, expeditionsJson, new Date()]);
      return { ok: true, message: 'Wilayah baru berhasil ditambahkan!' };
    }
  } catch (error) {
    return { ok: false, message: 'Gagal menyimpan wilayah: ' + error.message };
  }
}

// Endpoint Hapus Wilayah
function deleteRegion(regionId) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Regions');
    const lastRow = sheet.getLastRow();
    const ids = sheet.getRange(1, 1, lastRow, 1).getValues().map(function(row) { return row[0].toString(); });
    const index = ids.indexOf(regionId);
    
    if (index !== -1) {
      sheet.deleteRow(index + 1);
      return { ok: true, message: 'Wilayah berhasil dihapus.' };
    }
    return { ok: false, message: 'Wilayah tidak ditemukan.' };
  } catch (error) {
    return { ok: false, message: 'Gagal menghapus wilayah: ' + error.message };
  }
}
