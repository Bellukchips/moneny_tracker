// =============================================
// KEUANGAN APP - Google Apps Script Backend
// v4.0 - Fixed: Transfer MENAMBAH totalBudget
// =============================================
const SPREADSHEET_ID = '';
const SHEET_NAMES = {
  TRANSACTIONS: 'Transaksi',
  WALLETS: 'Wallet',
  CATEGORIES: 'Kategori',
  BUDGETS: 'Budget',
  SETTINGS: 'Settings',
  DEBTS: 'HutangPiutang'
};

// ─────────────────────────────────────────────
// SETUP
// ─────────────────────────────────────────────

function doGet(e) {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('Keuangan App')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0,maximum-scale=1.0, user-scalable=no');
}

function getSpreadsheet() {
  if (SPREADSHEET_ID && SPREADSHEET_ID.trim() !== '') {
    try {
      return SpreadsheetApp.openById(SPREADSHEET_ID.trim());
    } catch (e) {
      throw new Error('SPREADSHEET_ID tidak valid: ' + e.message);
    }
  }
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) return ss;
  } catch (e) { }
  throw new Error(
    'Tidak bisa menemukan Spreadsheet. ' +
    'Isi variabel SPREADSHEET_ID di baris atas Code.gs dengan ID spreadsheetmu, ' +
    'lalu deploy ulang sebagai Web App.'
  );
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function initializeSheets() {
  const ss = getSpreadsheet();

  // ── Transaksi ──────────────────────────────────────────────────────────────
  const TX_HEADERS = ['ID', 'Tanggal', 'Tipe', 'Kategori', 'Wallet', 'Wallet Tujuan', 'Jumlah', 'Catatan', 'Created At', 'Budget ID'];
  let txSheet = ss.getSheetByName(SHEET_NAMES.TRANSACTIONS);
  if (!txSheet) {
    txSheet = ss.insertSheet(SHEET_NAMES.TRANSACTIONS);
    txSheet.appendRow(TX_HEADERS);
    txSheet.getRange(1, 1, 1, TX_HEADERS.length).setFontWeight('bold').setBackground('#1a1a2e').setFontColor('#fff');
    txSheet.setFrozenRows(1);
  } else {
    var existingTx = txSheet.getRange(1, 1, 1, Math.max(txSheet.getLastColumn(), 1)).getValues()[0];
    TX_HEADERS.forEach(function (h) {
      if (existingTx.indexOf(h) === -1) {
        txSheet.getRange(1, existingTx.length + 1).setValue(h);
        existingTx.push(h);
      }
    });
  }

  // ── Wallet ─────────────────────────────────────────────────────────────────
  var walletSheet = ss.getSheetByName(SHEET_NAMES.WALLETS);
  if (!walletSheet) {
    walletSheet = ss.insertSheet(SHEET_NAMES.WALLETS);
    walletSheet.appendRow(['ID', 'Nama', 'Tipe', 'Saldo Awal', 'Warna', 'Icon', 'Aktif']);
    walletSheet.getRange(1, 1, 1, 7).setFontWeight('bold').setBackground('#1a1a2e').setFontColor('#fff');
    walletSheet.setFrozenRows(1);
    walletSheet.appendRow([generateId(), 'Cash', 'cash', 0, '#4CAF50', 'wallet', true]);
    walletSheet.appendRow([generateId(), 'BCA', 'bank', 0, '#2196F3', 'bank', true]);
    walletSheet.appendRow([generateId(), 'GoPay', 'ewallet', 0, '#FF5722', 'phone', true]);
  }

  // ── Kategori ───────────────────────────────────────────────────────────────
  var catSheet = ss.getSheetByName(SHEET_NAMES.CATEGORIES);
  if (!catSheet) {
    catSheet = ss.insertSheet(SHEET_NAMES.CATEGORIES);
    catSheet.appendRow(['ID', 'Nama', 'Tipe', 'Warna', 'Icon', 'Aktif']);
    catSheet.getRange(1, 1, 1, 6).setFontWeight('bold').setBackground('#1a1a2e').setFontColor('#fff');
    catSheet.setFrozenRows(1);
    var defaultCats = [
      ['Makanan & Minuman', 'pengeluaran', '#FF6B6B', 'utensils'],
      ['Transportasi', 'pengeluaran', '#4ECDC4', 'car'],
      ['Belanja', 'pengeluaran', '#45B7D1', 'bag-shopping'],
      ['Hiburan', 'pengeluaran', '#96CEB4', 'film'],
      ['Kesehatan', 'pengeluaran', '#FFEAA7', 'heart-pulse'],
      ['Pendidikan', 'pengeluaran', '#DDA0DD', 'graduation-cap'],
      ['Tagihan', 'pengeluaran', '#F0E68C', 'file-invoice'],
      ['Lainnya', 'pengeluaran', '#D3D3D3', 'ellipsis'],
      ['Gaji', 'pemasukan', '#00CED1', 'briefcase'],
      ['Freelance', 'pemasukan', '#98FB98', 'laptop'],
      ['Bisnis', 'pemasukan', '#FFD700', 'chart-line'],
      ['Investasi', 'pemasukan', '#87CEEB', 'coins'],
      ['Hadiah', 'pemasukan', '#FFB6C1', 'gift'],
      ['Lainnya', 'pemasukan', '#C8A2C8', 'ellipsis']
    ];
    defaultCats.forEach(function (row) { catSheet.appendRow([generateId()].concat(row).concat([true])); });
  }

  // ── Budget ─────────────────────────────────────────────────────────────────
  // Kolom 'Total Budget Base' = anggaran awal yang diset user (tetap)
  // Kolom 'Total Budget'      = Base + semua transfer yang dialokasikan ke budget ini (bertambah saat transfer masuk)
  const BD_HEADERS = ['ID', 'Nama', 'Periode', 'Bulan', 'Tahun', 'Total Budget Base', 'Total Budget', 'Kategori IDs', 'Wallet IDs', 'Aktif', 'Created At'];
  var budgetSheet = ss.getSheetByName(SHEET_NAMES.BUDGETS);
  if (!budgetSheet) {
    budgetSheet = ss.insertSheet(SHEET_NAMES.BUDGETS);
    budgetSheet.appendRow(BD_HEADERS);
    budgetSheet.getRange(1, 1, 1, BD_HEADERS.length).setFontWeight('bold').setBackground('#1a1a2e').setFontColor('#fff');
    budgetSheet.setFrozenRows(1);
  } else {
    var existingBd = budgetSheet.getRange(1, 1, 1, Math.max(budgetSheet.getLastColumn(), 1)).getValues()[0];
    BD_HEADERS.forEach(function (h) {
      if (existingBd.indexOf(h) === -1) {
        budgetSheet.getRange(1, existingBd.length + 1).setValue(h);
        existingBd.push(h);
      }
    });
    // Migrasi: jika kolom 'Total Budget Base' belum ada tapi 'Total Budget' ada,
    // isi 'Total Budget Base' dengan nilai 'Total Budget' yang ada sekarang
    var hdrs = budgetSheet.getRange(1, 1, 1, budgetSheet.getLastColumn()).getValues()[0];
    var hasTBB = hdrs.some(function (h) { return String(h).trim() === 'Total Budget Base'; });
    if (!hasTBB) {
      var allData = budgetSheet.getDataRange().getValues();
      var tbIdx = hdrs.map(function (h) { return String(h).trim(); }).indexOf('Total Budget');
      var tbbIdx = hdrs.map(function (h) { return String(h).trim(); }).indexOf('Total Budget Base');
      if (tbIdx >= 0 && tbbIdx >= 0) {
        for (var i = 1; i < allData.length; i++) {
          if (!allData[i][tbbIdx]) {
            budgetSheet.getRange(i + 1, tbbIdx + 1).setValue(allData[i][tbIdx] || 0);
          }
        }
      }
    }
  }

  // ── Settings ───────────────────────────────────────────────────────────────
  var settingsSheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
  if (!settingsSheet) {
    settingsSheet = ss.insertSheet(SHEET_NAMES.SETTINGS);
    settingsSheet.appendRow(['Key', 'Value']);
    settingsSheet.appendRow(['currency', 'IDR']);
    settingsSheet.appendRow(['currency_symbol', 'Rp']);
    settingsSheet.appendRow(['app_name', 'Keuangan App']);
  }

  // ── Hutang Piutang ─────────────────────────────────────────────────────────
  const HP_HEADERS = ['ID', 'Tipe', 'Nama Pihak', 'Jumlah Awal', 'Jumlah Lunas', 'Tanggal Mulai', 'Tanggal Jatuh Tempo', 'Status', 'Wallet', 'Catatan', 'Created At'];
  var debtSheet = ss.getSheetByName(SHEET_NAMES.DEBTS);
  if (!debtSheet) {
    debtSheet = ss.insertSheet(SHEET_NAMES.DEBTS);
    debtSheet.appendRow(HP_HEADERS);
    debtSheet.getRange(1, 1, 1, HP_HEADERS.length).setFontWeight('bold').setBackground('#1a1a2e').setFontColor('#fff');
    debtSheet.setFrozenRows(1);
  } else {
    var existingHp = debtSheet.getRange(1, 1, 1, Math.max(debtSheet.getLastColumn(), 1)).getValues()[0];
    HP_HEADERS.forEach(function (h) {
      if (existingHp.indexOf(h) === -1) {
        debtSheet.getRange(1, existingHp.length + 1).setValue(h);
        existingHp.push(h);
      }
    });
  }

  return { success: true, message: 'Sheets initialized/migrated successfully' };
}

// ─────────────────────────────────────────────
// HELPERS
// ─────────────────────────────────────────────

function generateId() {
  return Utilities.getUuid().substring(0, 8).toUpperCase();
}

function getSheet(name) {
  const ss = getSpreadsheet();
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    initializeSheets();
    sheet = ss.getSheetByName(name);
  }
  if (!sheet) throw new Error('Sheet "' + name + '" tidak bisa dibuat.');
  return sheet;
}

// Selalu mapping by header name — immune terhadap pergeseran kolom
function sheetToObjects(sheet) {
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  var headers = data[0].map(function (h) { return String(h).trim(); });
  return data.slice(1).map(function (row) {
    var obj = {};
    headers.forEach(function (h, i) { obj[h] = row[i]; });
    return obj;
  });
}

function formatDate(date) {
  if (!date) return '';
  try {
    var d = new Date(date);
    if (isNaN(d.getTime())) return '';
    return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  } catch (e) { return ''; }
}

function getColIndex(sheet, headerName) {
  var headers = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 1)).getValues()[0];
  var idx = headers.map(function (h) { return String(h).trim(); }).indexOf(headerName);
  if (idx === -1) throw new Error('Kolom "' + headerName + '" tidak ditemukan di sheet ' + sheet.getName());
  return idx + 1; // 1-based
}

// ─────────────────────────────────────────────
// WALLET
// ─────────────────────────────────────────────

function getWallets() {
  try {
    var sheet = getSheet(SHEET_NAMES.WALLETS);
    var wallets = sheetToObjects(sheet).filter(function (w) {
      var v = w['Aktif']; return v === true || v === 'TRUE' || v === 'true';
    });
    var transactions = getTransactionsRaw();
    return wallets.map(function (w) {
      var balance = Number(w['Saldo Awal']) || 0;
      transactions.forEach(function (tx) {
        var jumlah = Number(tx['Jumlah']) || 0;
        if (tx['Tipe'] === 'pemasukan' && tx['Wallet'] === w['ID']) balance += jumlah;
        if (tx['Tipe'] === 'pengeluaran' && tx['Wallet'] === w['ID']) balance -= jumlah;
        if (tx['Tipe'] === 'transfer') {
          if (tx['Wallet'] === w['ID']) balance -= jumlah;
          if (tx['Wallet Tujuan'] === w['ID']) balance += jumlah;
        }
      });
      return { id: w['ID'], nama: w['Nama'], tipe: w['Tipe'], saldo: balance, saldoAwal: Number(w['Saldo Awal']) || 0, warna: w['Warna'], icon: w['Icon'] };
    });
  } catch (e) { return { error: e.message }; }
}

function addWallet(data) {
  try {
    var id = generateId();
    getSheet(SHEET_NAMES.WALLETS).appendRow([id, data.nama, data.tipe, Number(data.saldoAwal) || 0, data.warna || '#888888', data.icon || 'wallet', true]);
    return { success: true, id: id };
  } catch (e) { return { error: e.message }; }
}

function updateWallet(data) {
  try {
    var sheet = getSheet(SHEET_NAMES.WALLETS);
    var values = sheet.getDataRange().getValues();
    for (var i = 1; i < values.length; i++) {
      if (values[i][0] === data.id) {
        sheet.getRange(i + 1, 2).setValue(data.nama);
        sheet.getRange(i + 1, 3).setValue(data.tipe);
        sheet.getRange(i + 1, 4).setValue(Number(data.saldoAwal) || 0);
        sheet.getRange(i + 1, 5).setValue(data.warna);
        sheet.getRange(i + 1, 6).setValue(data.icon);
        return { success: true };
      }
    }
    return { error: 'Wallet tidak ditemukan' };
  } catch (e) { return { error: e.message }; }
}

function deleteWallet(id) {
  try {
    var sheet = getSheet(SHEET_NAMES.WALLETS);
    var values = sheet.getDataRange().getValues();
    for (var i = 1; i < values.length; i++) {
      if (values[i][0] === id) { sheet.getRange(i + 1, 7).setValue(false); return { success: true }; }
    }
    return { error: 'Wallet tidak ditemukan' };
  } catch (e) { return { error: e.message }; }
}

// ─────────────────────────────────────────────
// KATEGORI
// ─────────────────────────────────────────────

function getCategories() {
  try {
    return sheetToObjects(getSheet(SHEET_NAMES.CATEGORIES))
      .filter(function (c) { var v = c['Aktif']; return v === true || v === 'TRUE' || v === 'true'; })
      .map(function (c) { return { id: c['ID'], nama: c['Nama'], tipe: c['Tipe'], warna: c['Warna'], icon: c['Icon'] }; });
  } catch (e) { return { error: e.message }; }
}

function addCategory(data) {
  try {
    var id = generateId();
    getSheet(SHEET_NAMES.CATEGORIES).appendRow([id, data.nama, data.tipe, data.warna || '#888888', data.icon || 'tag', true]);
    return { success: true, id: id };
  } catch (e) { return { error: e.message }; }
}

function deleteCategory(id) {
  try {
    var sheet = getSheet(SHEET_NAMES.CATEGORIES);
    var values = sheet.getDataRange().getValues();
    for (var i = 1; i < values.length; i++) {
      if (values[i][0] === id) { sheet.getRange(i + 1, 6).setValue(false); return { success: true }; }
    }
    return { error: 'Kategori tidak ditemukan' };
  } catch (e) { return { error: e.message }; }
}

// ─────────────────────────────────────────────
// TRANSAKSI
// ─────────────────────────────────────────────

function getTransactionsRaw() {
  return sheetToObjects(getSheet(SHEET_NAMES.TRANSACTIONS));
}

function getTransactions(filter) {
  try {
    var txs = getTransactionsRaw();
    if (filter) {
      if (filter.bulan && filter.tahun) {
        txs = txs.filter(function (tx) {
          var d = new Date(tx['Tanggal']);
          return d.getMonth() + 1 === Number(filter.bulan) && d.getFullYear() === Number(filter.tahun);
        });
      }
      if (filter.tipe) txs = txs.filter(function (tx) { return tx['Tipe'] === filter.tipe; });
      if (filter.walletId) txs = txs.filter(function (tx) { return tx['Wallet'] === filter.walletId || tx['Wallet Tujuan'] === filter.walletId; });
    }
    return txs
      .sort(function (a, b) { return new Date(b['Tanggal']) - new Date(a['Tanggal']); })
      .map(function (tx) {
        return {
          id: String(tx['ID']),
          tanggal: formatDate(tx['Tanggal']),
          tipe: tx['Tipe'],
          kategori: tx['Kategori'] || '',
          wallet: tx['Wallet'] || '',
          walletTujuan: tx['Wallet Tujuan'] || '',
          jumlah: Number(tx['Jumlah']) || 0,
          catatan: tx['Catatan'] || '',
          budgetId: tx['Budget ID'] ? String(tx['Budget ID']).trim() : ''
        };
      });
  } catch (e) { return { error: e.message }; }
}

function addTransaction(data) {
  try {
    var sheet = getSheet(SHEET_NAMES.TRANSACTIONS);
    var id = generateId();
    sheet.appendRow([
      id,
      new Date(data.tanggal),
      data.tipe,
      data.kategori || '',
      data.wallet,
      data.walletTujuan || '',
      Number(data.jumlah),
      data.catatan || '',
      new Date(),
      data.budgetId || ''
    ]);
    return { success: true, id: id };
  } catch (e) { return { error: e.message }; }
}

function updateTransaction(data) {
  try {
    var sheet = getSheet(SHEET_NAMES.TRANSACTIONS);
    var values = sheet.getDataRange().getValues();
    var headers = values[0].map(function (h) { return String(h).trim(); });
    function col(name) { return headers.indexOf(name) + 1; }
    for (var i = 1; i < values.length; i++) {
      if (String(values[i][0]).trim() === String(data.id).trim()) {
        sheet.getRange(i + 1, col('Tanggal')).setValue(new Date(data.tanggal));
        sheet.getRange(i + 1, col('Tipe')).setValue(data.tipe);
        sheet.getRange(i + 1, col('Kategori')).setValue(data.kategori || '');
        sheet.getRange(i + 1, col('Wallet')).setValue(data.wallet);
        sheet.getRange(i + 1, col('Wallet Tujuan')).setValue(data.walletTujuan || '');
        sheet.getRange(i + 1, col('Jumlah')).setValue(Number(data.jumlah));
        sheet.getRange(i + 1, col('Catatan')).setValue(data.catatan || '');
        sheet.getRange(i + 1, col('Budget ID')).setValue(data.budgetId || '');
        return { success: true };
      }
    }
    return { error: 'Transaksi tidak ditemukan' };
  } catch (e) { return { error: e.message }; }
}

function deleteTransaction(id) {
  try {
    var sheet = getSheet(SHEET_NAMES.TRANSACTIONS);
    var values = sheet.getDataRange().getValues();
    for (var i = 1; i < values.length; i++) {
      if (String(values[i][0]).trim() === String(id).trim()) { sheet.deleteRow(i + 1); return { success: true }; }
    }
    return { error: 'Transaksi tidak ditemukan' };
  } catch (e) { return { error: e.message }; }
}

// ─────────────────────────────────────────────
// BUDGET
//
// ══════════════════════════════════════════════
// CARA KERJA TRANSFER → BUDGET (DIPERBAIKI v4):
// ══════════════════════════════════════════════
//
// Budget punya dua nilai anggaran:
//   · totalBudgetBase  = anggaran awal yang di-set user (tetap, disimpan di sheet)
//   · totalBudget      = Base + semua transfer yang masuk (dinamis, dihitung realtime)
//
// Ketika ada Transfer dengan budgetId:
//   → totalBudget BERTAMBAH sebesar jumlah transfer
//   → totalTransferMasuk mencatat berapa total dana yang sudah masuk via transfer
//   → sisa = totalBudget - terpakai
//
// Pengeluaran (tipe=pengeluaran) yang cocok filter kategori/wallet:
//   → terpakai bertambah
//   → sisa berkurang
//
// Contoh alur:
//   Budget "Tabungan Liburan" — Base = Rp 0
//   Transfer Rp 500.000 → totalBudget = Rp 500.000, sisa = Rp 500.000
//   Transfer Rp 300.000 → totalBudget = Rp 800.000, sisa = Rp 800.000
//   Pengeluaran Rp 200.000 (sesuai filter) → terpakai = Rp 200.000, sisa = Rp 600.000
//
// ─────────────────────────────────────────────

function getBudgets() {
  try {
    var sheet = getSheet(SHEET_NAMES.BUDGETS);
    var budgets = sheetToObjects(sheet).filter(function (b) {
      var v = b['Aktif']; return v === true || v === 'TRUE' || v === 'true';
    });
    var transactions = getTransactionsRaw();

    return budgets.map(function (b) {
      var bulan = Number(b['Bulan']);
      var tahun = Number(b['Tahun']);
      var budgetId = String(b['ID']).trim();

      // Ambil base budget — coba kolom 'Total Budget Base' dulu, fallback ke 'Total Budget'
      var totalBudgetBase = Number(b['Total Budget Base']) || Number(b['Total Budget']) || 0;

      var kategoriIds = b['Kategori IDs']
        ? String(b['Kategori IDs']).split(',').map(function (x) { return x.trim(); }).filter(Boolean)
        : [];
      var walletIds = b['Wallet IDs']
        ? String(b['Wallet IDs']).split(',').map(function (x) { return x.trim(); }).filter(Boolean)
        : [];

      var terpakai = 0;  // total pengeluaran yang memotong budget
      var totalTransferMasuk = 0; // total dana masuk via transfer

      transactions.forEach(function (tx) {
        var d = new Date(tx['Tanggal']);
        if (isNaN(d.getTime())) return;
        // Budget tidak dibatasi bulan/tahun tertentu untuk transfer — transfer kapanpun bisa masuk
        // Tapi pengeluaran hanya dihitung untuk bulan/tahun budget
        var jumlah = Number(tx['Jumlah']) || 0;

        if (tx['Tipe'] === 'pengeluaran') {
          // Pengeluaran hanya dihitung untuk periode budget
          if (d.getMonth() + 1 !== bulan || d.getFullYear() !== tahun) return;
          var matchKat = kategoriIds.length === 0 || kategoriIds.indexOf(String(tx['Kategori']).trim()) !== -1;
          var matchWallet = walletIds.length === 0 || walletIds.indexOf(String(tx['Wallet']).trim()) !== -1;
          if (matchKat && matchWallet) terpakai += jumlah;
        }

        if (tx['Tipe'] === 'transfer') {
          // Transfer yang dialokasikan ke budget ini → MENAMBAH total budget
          var txBudgetId = tx['Budget ID'] ? String(tx['Budget ID']).trim() : '';
          if (txBudgetId !== '' && txBudgetId === budgetId) {
            totalTransferMasuk += jumlah;
            Logger.log('✓ Transfer masuk ke budget "' + b['Nama'] + '": +Rp ' + jumlah + ' (total transfer: Rp ' + totalTransferMasuk + ')');
          }
        }
      });

      // totalBudget = anggaran awal + semua dana masuk via transfer
      var totalBudget = totalBudgetBase + totalTransferMasuk;
      var sisa = totalBudget - terpakai;
      var persentase = totalBudget > 0 ? Math.min(100, Math.round(terpakai / totalBudget * 100)) : 0;

      return {
        id: budgetId,
        nama: b['Nama'],
        periode: b['Periode'] || 'bulanan',
        bulan: bulan,
        tahun: tahun,
        totalBudgetBase: totalBudgetBase,    // anggaran awal (tetap)
        totalBudget: totalBudget,         // anggaran total termasuk transfer masuk
        totalTransferMasuk: totalTransferMasuk,  // berapa yang sudah masuk via transfer
        terpakai: terpakai,
        sisa: sisa,
        persentase: persentase,
        kategoriIds: kategoriIds,
        walletIds: walletIds
      };
    });
  } catch (e) { return { error: e.message }; }
}

function addBudget(data) {
  try {
    var sheet = getSheet(SHEET_NAMES.BUDGETS);
    var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn())
                       .getValues()[0]
                       .map(function(h){ return String(h).trim(); });
    
    var base = Number(data.totalBudget) || Number(data.totalBudgetBase) || 0;
    var id   = generateId();
    
    // Buat row kosong sebanyak jumlah kolom yang ada
    var newRow = new Array(headers.length).fill('');
    
    function setCol(name, val) {
      var idx = headers.indexOf(name);
      if (idx >= 0) newRow[idx] = val;
    }
    
    setCol('ID',                id);
    setCol('Nama',              data.nama);
    setCol('Periode',           data.periode || 'bulanan');
    setCol('Bulan',             Number(data.bulan));
    setCol('Tahun',             Number(data.tahun));
    setCol('Total Budget',      base);
    setCol('Total Budget Base', base); // hanya ditulis kalau kolomnya ada
    setCol('Kategori IDs',      (data.kategoriIds || []).join(','));
    setCol('Wallet IDs',        (data.walletIds   || []).join(','));
    setCol('Aktif',             true);
    setCol('Created At',        new Date());
    
    sheet.appendRow(newRow);
    return { success: true, id: id };
  } catch(e) { return { error: e.message }; }
}
function updateBudget(data) {
  try {
    var sheet   = getSheet(SHEET_NAMES.BUDGETS);
    var values  = sheet.getDataRange().getValues();
    var headers = values[0].map(function(h){ return String(h).trim(); });
    
    function col(name) {
      var idx = headers.indexOf(name);
      return idx === -1 ? null : idx + 1; // 1-based
    }
    
    var base = Number(data.totalBudget) || 0;
    
    for (var i = 1; i < values.length; i++) {
      if (String(values[i][0]).trim() !== String(data.id).trim()) continue;
      
      var updates = {
        'Nama':               data.nama,
        'Periode':            data.periode || 'bulanan',
        'Bulan':              Number(data.bulan),
        'Tahun':              Number(data.tahun),
        'Total Budget':       base,
        'Total Budget Base':  base,
        'Kategori IDs':       (data.kategoriIds || []).join(','),
        'Wallet IDs':         (data.walletIds   || []).join(',')
      };
      
      Object.keys(updates).forEach(function(name) {
        var c = col(name);
        if (c) sheet.getRange(i + 1, c).setValue(updates[name]);
      });
      
      return { success: true };
    }
    return { error: 'Budget tidak ditemukan' };
  } catch(e) { return { error: e.message }; }
}

function deleteBudget(id) {
  try {
    var sheet = getSheet(SHEET_NAMES.BUDGETS);
    var values = sheet.getDataRange().getValues();
    var headers = values[0].map(function (h) { return String(h).trim(); });
    var aktifCol = headers.indexOf('Aktif') + 1;
    for (var i = 1; i < values.length; i++) {
      if (String(values[i][0]).trim() === String(id).trim()) {
        sheet.getRange(i + 1, aktifCol).setValue(false);
        return { success: true };
      }
    }
    return { error: 'Budget tidak ditemukan' };
  } catch (e) { return { error: e.message }; }
}

// ─────────────────────────────────────────
// GET TRANSACTIONS BY BUDGET
// ─────────────────────────────────────────
function getTransactionsByBudget(budgetId) {
  try {
    const sheet = getSheet(SHEET_NAMES.BUDGETS);
    const budgets = sheetToObjects(sheet);
    const b = budgets.find(row => row['ID'] === budgetId);
    if (!b) return { error: 'Budget tidak ditemukan' };

    const bulan = Number(b['Bulan']);
    const tahun = Number(b['Tahun']);

    const kategoriIds = b['Kategori IDs']
      ? b['Kategori IDs'].toString().split(',').map(x => x.trim()).filter(x => x)
      : [];
    const walletIds = b['Wallet IDs']
      ? b['Wallet IDs'].toString().split(',').map(x => x.trim()).filter(x => x)
      : [];

    const cats = sheetToObjects(getSheet(SHEET_NAMES.CATEGORIES));
    const wallets = sheetToObjects(getSheet(SHEET_NAMES.WALLETS));
    const catMap = {}; cats.forEach(c => { catMap[c['ID']] = c['Nama']; });
    const walletMap = {}; wallets.forEach(w => { walletMap[w['ID']] = w['Nama']; });

    const txs = getTransactionsRaw().filter(tx => {
      if (tx['Tipe'] !== 'pengeluaran') return false;
      const d = new Date(tx['Tanggal']);
      if (d.getMonth() + 1 !== bulan || d.getFullYear() !== tahun) return false;
      const matchWallet = walletIds.length === 0 || walletIds.includes(tx['Wallet'].toString().trim());
      const matchKat = kategoriIds.length === 0 || kategoriIds.includes(tx['Kategori'].toString().trim());
      return matchWallet && matchKat;
    });

    return {
      budget: {
        id: b['ID'],
        nama: b['Nama'],
        bulan,
        tahun,
        totalBudget: Number(b['Total Budget']) || 0,
        kategoriIds,
        walletIds
      },
      transactions: txs
        .sort((a, z) => new Date(z['Tanggal']) - new Date(a['Tanggal']))
        .map(tx => ({
          id: tx['ID'],
          tanggal: formatDate(tx['Tanggal']),
          kategori: tx['Kategori'],
          kategoriNama: catMap[tx['Kategori']] || tx['Kategori'] || 'Lainnya',
          wallet: tx['Wallet'],
          walletNama: walletMap[tx['Wallet']] || tx['Wallet'] || '-',
          jumlah: Number(tx['Jumlah']) || 0,
          catatan: tx['Catatan'] || ''
        })),
      catMap,
      walletMap
    };
  } catch (e) { return { error: e.message }; }
}
// ─────────────────────────────────────────────
// HUTANG PIUTANG
// ─────────────────────────────────────────────

function getDebts() {
  try {
    var rows = sheetToObjects(getSheet(SHEET_NAMES.DEBTS));
    var now = new Date();
    return rows.map(function (d) {
      var jumlahAwal = Number(d['Jumlah Awal']) || 0;
      var jumlahLunas = Number(d['Jumlah Lunas']) || 0;
      var sisa = jumlahAwal - jumlahLunas;
      var jt = d['Tanggal Jatuh Tempo'] ? new Date(d['Tanggal Jatuh Tempo']) : null;
      var overdue = jt && !isNaN(jt.getTime()) && d['Status'] === 'aktif' && jt < now;
      return {
        id: String(d['ID']),
        tipe: d['Tipe'],
        namaPihak: d['Nama Pihak'],
        jumlahAwal: jumlahAwal,
        jumlahLunas: jumlahLunas,
        sisaTagihan: sisa,
        tanggalMulai: formatDate(d['Tanggal Mulai']),
        tanggalJatuhTempo: formatDate(d['Tanggal Jatuh Tempo']),
        status: d['Status'] || 'aktif',
        wallet: d['Wallet'] || '',
        catatan: d['Catatan'] || '',
        persentaseLunas: jumlahAwal > 0 ? Math.min(100, Math.round(jumlahLunas / jumlahAwal * 100)) : 0,
        overdue: overdue
      };
    });
  } catch (e) { return { error: e.message }; }
}

function addDebt(data) {
  try {
    var id = generateId();
    getSheet(SHEET_NAMES.DEBTS).appendRow([
      id,
      data.tipe,
      data.namaPihak,
      Number(data.jumlahAwal),
      0,
      data.tanggalMulai ? new Date(data.tanggalMulai) : new Date(),
      data.tanggalJatuhTempo ? new Date(data.tanggalJatuhTempo) : '',
      'aktif',
      data.wallet || '',
      data.catatan || '',
      new Date()
    ]);
    return { success: true, id: id };
  } catch (e) { return { error: e.message }; }
}

function updateDebt(data) {
  try {
    var sheet = getSheet(SHEET_NAMES.DEBTS);
    var values = sheet.getDataRange().getValues();
    var headers = values[0].map(function (h) { return String(h).trim(); });
    function col(name) { return headers.indexOf(name) + 1; }
    for (var i = 1; i < values.length; i++) {
      if (String(values[i][0]).trim() === String(data.id).trim()) {
        sheet.getRange(i + 1, col('Tipe')).setValue(data.tipe);
        sheet.getRange(i + 1, col('Nama Pihak')).setValue(data.namaPihak);
        sheet.getRange(i + 1, col('Jumlah Awal')).setValue(Number(data.jumlahAwal));
        sheet.getRange(i + 1, col('Tanggal Mulai')).setValue(data.tanggalMulai ? new Date(data.tanggalMulai) : '');
        sheet.getRange(i + 1, col('Tanggal Jatuh Tempo')).setValue(data.tanggalJatuhTempo ? new Date(data.tanggalJatuhTempo) : '');
        sheet.getRange(i + 1, col('Wallet')).setValue(data.wallet || '');
        sheet.getRange(i + 1, col('Catatan')).setValue(data.catatan || '');
        return { success: true };
      }
    }
    return { error: 'Data tidak ditemukan' };
  } catch (e) { return { error: e.message }; }
}

function payDebt(data) {
  try {
    var sheet = getSheet(SHEET_NAMES.DEBTS);
    var values = sheet.getDataRange().getValues();
    var headers = values[0].map(function (h) { return String(h).trim(); });
    function col(name) { return headers.indexOf(name) + 1; }
    function colIdx(name) { return headers.indexOf(name); }
    for (var i = 1; i < values.length; i++) {
      if (String(values[i][0]).trim() === String(data.id).trim()) {
        var jumlahAwal = Number(values[i][colIdx('Jumlah Awal')]) || 0;
        var lunasBefore = Number(values[i][colIdx('Jumlah Lunas')]) || 0;
        var lunasNow = Math.min(lunasBefore + (Number(data.jumlahBayar) || 0), jumlahAwal);
        sheet.getRange(i + 1, col('Jumlah Lunas')).setValue(lunasNow);
        var status = lunasNow >= jumlahAwal ? 'lunas' : 'aktif';
        sheet.getRange(i + 1, col('Status')).setValue(status);
        return { success: true, lunasNow: lunasNow, status: status };
      }
    }
    return { error: 'Data tidak ditemukan' };
  } catch (e) { return { error: e.message }; }
}

function deleteDebt(id) {
  try {
    var sheet = getSheet(SHEET_NAMES.DEBTS);
    var values = sheet.getDataRange().getValues();
    for (var i = 1; i < values.length; i++) {
      if (String(values[i][0]).trim() === String(id).trim()) { sheet.deleteRow(i + 1); return { success: true }; }
    }
    return { error: 'Data tidak ditemukan' };
  } catch (e) { return { error: e.message }; }
}

function getDebtSummary() {
  try {
    var debts = getDebts();
    if (debts.error) return debts;
    var active = debts.filter(function (d) { return d.status === 'aktif'; });
    var hutang = active.filter(function (d) { return d.tipe === 'hutang'; });
    var piutang = active.filter(function (d) { return d.tipe === 'piutang'; });
    var overdue = active.filter(function (d) { return d.overdue; });
    return {
      totalHutang: hutang.reduce(function (s, d) { return s + d.sisaTagihan; }, 0),
      totalPiutang: piutang.reduce(function (s, d) { return s + d.sisaTagihan; }, 0),
      netPosition: piutang.reduce(function (s, d) { return s + d.sisaTagihan; }, 0) - hutang.reduce(function (s, d) { return s + d.sisaTagihan; }, 0),
      jumlahHutang: hutang.length,
      jumlahPiutang: piutang.length,
      overdueCount: overdue.length,
      overdueItems: overdue
    };
  } catch (e) { return { error: e.message }; }
}

// ─────────────────────────────────────────────
// LAPORAN & EXPORT
// ─────────────────────────────────────────────

function getMonthlyReport(bulan, tahun) {
  try {
    var b = Number(bulan) || (new Date().getMonth() + 1);
    var t = Number(tahun) || new Date().getFullYear();
    var txs = getTransactionsRaw().filter(function (tx) {
      var d = new Date(tx['Tanggal']);
      return d.getMonth() + 1 === b && d.getFullYear() === t;
    });
    var catMap = {}, walletMap = {};
    sheetToObjects(getSheet(SHEET_NAMES.CATEGORIES)).forEach(function (c) { catMap[c['ID']] = c['Nama']; });
    sheetToObjects(getSheet(SHEET_NAMES.WALLETS)).forEach(function (w) { walletMap[w['ID']] = w['Nama']; });

    var totalPemasukan = 0, totalPengeluaran = 0;
    var byKategori = {}, byWallet = {}, byMinggu = {};

    txs.forEach(function (tx) {
      var jumlah = Number(tx['Jumlah']) || 0;
      var catNama = catMap[tx['Kategori']] || tx['Kategori'] || 'Lainnya';
      var walNama = walletMap[tx['Wallet']] || tx['Wallet'] || '-';
      var minggu = 'Minggu ke-' + Math.ceil(new Date(tx['Tanggal']).getDate() / 7);
      if (tx['Tipe'] === 'pemasukan') {
        totalPemasukan += jumlah;
        if (!byKategori[catNama]) byKategori[catNama] = { pemasukan: 0, pengeluaran: 0 };
        byKategori[catNama].pemasukan += jumlah;
      }
      if (tx['Tipe'] === 'pengeluaran') {
        totalPengeluaran += jumlah;
        if (!byKategori[catNama]) byKategori[catNama] = { pemasukan: 0, pengeluaran: 0 };
        byKategori[catNama].pengeluaran += jumlah;
        byWallet[walNama] = (byWallet[walNama] || 0) + jumlah;
        byMinggu[minggu] = (byMinggu[minggu] || 0) + jumlah;
      }
    });

    var rows = txs
      .sort(function (a, b) { return new Date(a['Tanggal']) - new Date(b['Tanggal']); })
      .map(function (tx) {
        return {
          tanggal: formatDate(tx['Tanggal']),
          tipe: tx['Tipe'],
          kategori: catMap[tx['Kategori']] || tx['Kategori'] || '-',
          wallet: walletMap[tx['Wallet']] || tx['Wallet'] || '-',
          walletTujuan: tx['Tipe'] === 'transfer' ? (walletMap[tx['Wallet Tujuan']] || tx['Wallet Tujuan'] || '-') : '',
          jumlah: Number(tx['Jumlah']) || 0,
          catatan: tx['Catatan'] || ''
        };
      });

    return {
      bulan: b, tahun: t,
      totalPemasukan: totalPemasukan, totalPengeluaran: totalPengeluaran,
      saldo: totalPemasukan - totalPengeluaran,
      jumlahTransaksi: txs.length,
      byKategori: byKategori, byWallet: byWallet, byMinggu: byMinggu,
      rows: rows
    };
  } catch (e) { return { error: e.message }; }
}

function exportToCSV(bulan, tahun) {
  try {
    var report = getMonthlyReport(bulan, tahun);
    if (report.error) return { error: report.error };
    var MN = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
    var csv = 'Laporan Keuangan - ' + MN[report.bulan - 1] + ' ' + report.tahun + '\n';
    csv += 'Total Pemasukan,Rp ' + report.totalPemasukan.toLocaleString('id-ID') + '\n';
    csv += 'Total Pengeluaran,Rp ' + report.totalPengeluaran.toLocaleString('id-ID') + '\n';
    csv += 'Selisih,Rp ' + report.saldo.toLocaleString('id-ID') + '\n\n';
    csv += 'Tanggal,Tipe,Kategori,Wallet,Wallet Tujuan,Jumlah,Catatan\n';
    report.rows.forEach(function (r) {
      csv += r.tanggal + ',' + r.tipe + ',' + r.kategori + ',' + r.wallet + ',' + r.walletTujuan + ',' + r.jumlah + ',"' + r.catatan + '"\n';
    });
    return { success: true, csv: csv, filename: 'laporan-' + report.tahun + '-' + String(report.bulan).padStart(2, '0') + '.csv' };
  } catch (e) { return { error: e.message }; }
}

// ─────────────────────────────────────────────
// DASHBOARD
// ─────────────────────────────────────────────

function getDashboardData(bulan, tahun) {
  try {
    var b = Number(bulan) || (new Date().getMonth() + 1);
    var t = Number(tahun) || new Date().getFullYear();
    var txs = getTransactionsRaw().filter(function (tx) {
      var d = new Date(tx['Tanggal']);
      return d.getMonth() + 1 === b && d.getFullYear() === t;
    });

    var totalPemasukan = 0, totalPengeluaran = 0, totalTransfer = 0;
    var byKategoriPengeluaran = {}, byWallet = {}, byHari = {};

    txs.forEach(function (tx) {
      var jumlah = Number(tx['Jumlah']) || 0;
      var hari = formatDate(tx['Tanggal']);
      if (!byHari[hari]) byHari[hari] = { pemasukan: 0, pengeluaran: 0 };
      if (tx['Tipe'] === 'pemasukan') {
        totalPemasukan += jumlah;
        byHari[hari].pemasukan += jumlah;
      }
      if (tx['Tipe'] === 'pengeluaran') {
        totalPengeluaran += jumlah;
        byHari[hari].pengeluaran += jumlah;
        byKategoriPengeluaran[tx['Kategori']] = (byKategoriPengeluaran[tx['Kategori']] || 0) + jumlah;
        byWallet[tx['Wallet']] = (byWallet[tx['Wallet']] || 0) + jumlah;
      }
      if (tx['Tipe'] === 'transfer') totalTransfer += jumlah;
    });

    var wallets = getWallets();
    var totalSaldoWallet = Array.isArray(wallets) ? wallets.reduce(function (s, w) { return s + w.saldo; }, 0) : 0;

    return {
      bulan: b, tahun: t,
      totalPemasukan: totalPemasukan,
      totalPengeluaran: totalPengeluaran,
      totalTransfer: totalTransfer,
      saldo: totalPemasukan - totalPengeluaran,
      totalSaldoWallet: totalSaldoWallet,
      byKategoriPengeluaran: byKategoriPengeluaran,
      byWallet: byWallet,
      byHari: Object.keys(byHari).map(function (k) { return Object.assign({ tanggal: k }, byHari[k]); })
        .sort(function (a, b) { return a.tanggal.localeCompare(b.tanggal); }),
      jumlahTransaksi: txs.length
    };
  } catch (e) { return { error: e.message }; }
}

// ─────────────────────────────────────────────
// DEBUG
// ─────────────────────────────────────────────

function debugBudgetTransfer() {
  var txs = getTransactionsRaw();
  var transfers = txs.filter(function (tx) { return tx['Tipe'] === 'transfer'; });
  Logger.log('=== TRANSFER TRANSACTIONS ===');
  transfers.forEach(function (tx) {
    Logger.log('ID:' + tx['ID'] + ' | Budget ID:"' + tx['Budget ID'] + '" | Jumlah:' + tx['Jumlah'] + ' | Tanggal:' + tx['Tanggal']);
  });
  Logger.log('\n=== BUDGETS (Transfer MENAMBAH totalBudget) ===');
  var budgets = getBudgets();
  budgets.forEach(function (b) {
    Logger.log('Budget "' + b.nama + '"');
    Logger.log('  Base: Rp' + b.totalBudgetBase + ' | Transfer masuk: +Rp' + b.totalTransferMasuk);
    Logger.log('  Total budget: Rp' + b.totalBudget + ' | Terpakai: Rp' + b.terpakai + ' | Sisa: Rp' + b.sisa + ' (' + b.persentase + '%)');
  });
}
