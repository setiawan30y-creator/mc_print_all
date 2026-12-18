/**
 * APV MC Online — Aplikasi Transaksi Jual-Beli Valas & Cetak Epson LX-310 (10cm x 14cm)
 * Referensi Struktur: APV MC online.xlsm (PT ALMARA PUTRA VALASINDO)
 *
 * Sheet utama:
 * - "jual-beli" (otomatis fallback ke "jual_beli" jika menggunakan sheet hasil import Excel)
 * - "data_custumer" (data nasabah & ID CIF)
 * - "menu" (daftar valas, profil PT, kasir/counter, threshold)
 * - "rekening" (log mutasi transfer)
 */

var SHEET_ALIASES = {
  JUAL_BELI: ['jual-beli', 'jual_beli'],
  CUSTOMER: ['data_custumer', 'data_customer'],
  MENU: ['menu'],
  REKENING: ['rekening'],
  SETTINGS: ['pengaturan_app']
};

var DEFAULT_PROFILE = {
  ptName: 'PT ALMARA PUTRA VALASINDO',
  ptAddress: 'SUPERMALL KARAWACI jl.105 Boulevard Diponegoro basment barat eCenter WB #60H samping J&T',
  ptPhone: '081220449696',
  kasir: 'Ajayx',
  counter: 'yayan',
  userLogin: 'yayan',
  thresholdRp: 179900000,
  printPaperSize: 'receipt',
  printMode: 'full',
  printOrientation: 'portrait',
  printCopies: 2,
  offsetX: 0,
  offsetY: 0,
  defaultPrinter: 'lx310',
  lx310Orientation: 'portrait',
  lx310Copies: 2,
  lx310OffsetX: 0,
  lx310OffsetY: 0,
  lx3210PaperSize: 'nota165',
  lx3210Mode: 'template',
  lx3210Orientation: 'landscape',
  lx3210Copies: 1,
  lx3210OffsetX: 0,
  lx3210OffsetY: 0
};

var DEFAULT_VALAS = [
  { no: 1, code: 'USD', country: 'United States Dollar' },
  { no: 2, code: 'USD st', country: 'United States Dollar' },
  { no: 3, code: 'SGD', country: 'Singapore Dollar' },
  { no: 4, code: 'SGD Big', country: 'Singapore Dollar' },
  { no: 5, code: 'SAR', country: 'Saudi Arabia Riyal' },
  { no: 6, code: 'SAR 500', country: 'Saudi Arabia Riyal' },
  { no: 7, code: 'CNY', country: 'China Yuan Renminbi' },
  { no: 8, code: 'MYR', country: 'Malaysia Ringgit' },
  { no: 9, code: 'THB', country: 'Thailand Baht' },
  { no: 10, code: 'HKD', country: 'Hong Kong Dollar' },
  { no: 11, code: 'KRW', country: 'Korea (South) Won' },
  { no: 12, code: 'JPY', country: 'Japan Yen' },
  { no: 13, code: 'AUD', country: 'Australia Dollar' },
  { no: 14, code: 'PHP', country: 'Philippines Peso' },
  { no: 15, code: 'TWD', country: 'Taiwan New Dollar' },
  { no: 16, code: 'EUR', country: 'Euro Member Countries' },
  { no: 17, code: 'GBP', country: 'United Kingdom Pound' },
  { no: 18, code: 'CHF', country: 'Switzerland Franc' },
  { no: 19, code: 'BND', country: 'Brunei Darussalam Dollar' },
  { no: 20, code: 'AED', country: 'United Arab Emirates Dirham' },
  { no: 21, code: 'VND', country: 'Viet Nam Dong' },
  { no: 22, code: 'EGP', country: 'Egypt Pound Mesir' },
  { no: 23, code: 'TRY', country: 'Turkey Lira' },
  { no: 24, code: 'QAR', country: 'Qatar Riyal' },
  { no: 25, code: 'NZD', country: 'New Zealand Dollar' },
  { no: 26, code: 'INR', country: 'India Rupee' },
  { no: 27, code: 'RUB', country: 'Russia Ruble' },
  { no: 28, code: 'MOP', country: 'Macau Pataca' },
  { no: 29, code: 'AZN', country: 'Azerbaijan Manat' },
  { no: 30, code: 'CAD', country: 'Canada Dollar' },
  { no: 31, code: 'IQD', country: 'Iraq Dinar' }
];

var JUAL_BELI_HEADERS = [
  'ID', 'No', 'Tanggal', 'Invoice', 'ID CIF', 'Jenis', 'No Tlp', 'Nama Customer',
  'Item Ke', 'Valas', 'Rate', 'Qty', 'Total', 'Metode Bayar', 'Transfer', 'Cash',
  'ID CIF Penerima', 'No Tlp Penerima', 'Nama Penerima', 'Kasir', 'Counter',
  'Status Threshold', 'Warga Negara', 'Alamat', 'Jenis Nasabah', 'Tgl Update',
  'User Update', 'Status'
];

var CUSTOMER_HEADERS = [
  'No', 'IDPJK', 'KN', 'NO TLP 1', 'NO TLP 2', 'NAMA', 'tempat_lahir', 'tanggal_lahir',
  'ALAMAT', 'NO KTP', 'SELAIN KTP', 'no_cif', 'npwp', 'local_id', 'JENIS KELAMIN',
  'WARGA NEGARA', 'pekerjaan', 'NO REKENING', 'ID_jpg', 'tgldaftar', 'USER DAFTAR',
  'tgl_update', 'USER UPDATE'
];

function doGet(e) {
  var tpl = HtmlService.createTemplateFromFile('Index');
  return tpl.evaluate()
    .setTitle('APV MC Online — Transaksi Jual-Beli & Cetak LX-310')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('APV MC Online')
    .addItem('Buka Aplikasi Transaksi', 'openAppDialog')
    .addItem('Inisialisasi / Cek Struktur Sheet', 'setupSheetsMenu')
    .addToUi();
}

function openAppDialog() {
  var html = HtmlService.createTemplateFromFile('Index').evaluate()
    .setWidth(1280)
    .setHeight(820);
  SpreadsheetApp.getUi().showModalDialog(html, 'APV MC Online — Transaksi & Cetak LX-310');
}

function setupSheetsMenu() {
  var res = setupSheets();
  SpreadsheetApp.getUi().alert('Setup selesai!\nSheet aktif: ' + res.jualBeliSheet);
}

/* ==================== SPREADSHEET HELPERS ==================== */

function getSS_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) return ss;
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SPREADSHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  throw new Error('Spreadsheet tidak ditemukan. Jalankan dari Google Sheet atau atur SPREADSHEET_ID di Script Properties.');
}

function findSheet_(ss, aliases) {
  for (var i = 0; i < aliases.length; i++) {
    var sh = ss.getSheetByName(aliases[i]);
    if (sh) return sh;
  }
  return null;
}

function setupSheets() {
  var ss = getSS_();

  var jb = findSheet_(ss, SHEET_ALIASES.JUAL_BELI);
  if (!jb) {
    jb = ss.insertSheet('jual-beli');
    jb.getRange(1, 1, 1, JUAL_BELI_HEADERS.length).setValues([JUAL_BELI_HEADERS]);
    jb.getRange(1, 1, 1, JUAL_BELI_HEADERS.length).setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
    jb.setFrozenRows(1);
  }

  var cs = findSheet_(ss, SHEET_ALIASES.CUSTOMER);
  if (!cs) {
    cs = ss.insertSheet('data_custumer');
    cs.getRange(1, 1, 1, 1).setValue('DATA_CUSTUMER');
    cs.getRange(2, 1, 1, CUSTOMER_HEADERS.length).setValues([CUSTOMER_HEADERS]);
    cs.getRange(2, 1, 1, CUSTOMER_HEADERS.length).setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
    cs.setFrozenRows(2);
  }

  var mn = findSheet_(ss, SHEET_ALIASES.MENU);
  if (!mn) {
    mn = ss.insertSheet('menu');
    mn.getRange('G1:K1').setValues([['No', 'PT', 'Alamat', 'No.tlp', 'Path']]);
    mn.getRange('G2:J2').setValues([[1, DEFAULT_PROFILE.ptName, DEFAULT_PROFILE.ptAddress, DEFAULT_PROFILE.ptPhone]]);
    mn.getRange('G3:H4').setValues([['kasir', DEFAULT_PROFILE.kasir], ['counter', DEFAULT_PROFILE.counter]]);
    mn.getRange('P3:R3').setValues([['No', 'VALAS', 'NEGARA']]);
    var valasRows = DEFAULT_VALAS.map(function (v) { return [v.no, v.code, v.country]; });
    mn.getRange(4, 16, valasRows.length, 3).setValues(valasRows);
  }

  var rek = findSheet_(ss, SHEET_ALIASES.REKENING);
  if (!rek) {
    rek = ss.insertSheet('rekening');
    rek.getRange(1, 1, 1, 8).setValues([['No', 'tanggal', 'KETERANGAN', 'Status', 'Nominal', 'user input', 'tgl update', 'user update']]);
    rek.getRange(1, 1, 1, 8).setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
  }

  var cfg = findSheet_(ss, SHEET_ALIASES.SETTINGS);
  if (!cfg) {
    cfg = ss.insertSheet('pengaturan_app');
    cfg.getRange(1, 1, 1, 2).setValues([['Key', 'Value']]);
    var keys = Object.keys(DEFAULT_PROFILE);
    var cfgRows = keys.map(function (k) { return [k, DEFAULT_PROFILE[k]]; });
    cfg.getRange(2, 1, cfgRows.length, 2).setValues(cfgRows);
  }

  return {
    ok: true,
    jualBeliSheet: jb.getName(),
    customerSheet: cs.getName()
  };
}

/* ==================== DATE & NUMBER FORMATTERS ==================== */

function toIsoDate_(val) {
  if (!val && val !== 0) return '';
  if (Object.prototype.toString.call(val) === '[object Date]') {
    if (isNaN(val.getTime())) return '';
    return Utilities.formatDate(val, 'Asia/Jakarta', 'yyyy-MM-dd');
  }
  if (typeof val === 'number') {
    // Excel serial date fallback
    if (val > 20000 && val < 80000) {
      var d = new Date(Math.round((val - 25569) * 86400 * 1000));
      return Utilities.formatDate(d, 'Asia/Jakarta', 'yyyy-MM-dd');
    }
    return '';
  }
  var s = String(val).trim();
  if (!s) return '';
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  var parsed = new Date(s);
  if (!isNaN(parsed.getTime())) {
    return Utilities.formatDate(parsed, 'Asia/Jakarta', 'yyyy-MM-dd');
  }
  return s;
}

function toNum_(val) {
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  if (!val) return 0;
  var s = String(val).replace(/[^\d.-]/g, '');
  var n = parseFloat(s);
  return isNaN(n) ? 0 : n;
}

function toStr_(val) {
  if (val === null || val === undefined) return '';
  return String(val).trim();
}

/* ==================== HEADER RESOLVER ==================== */

function resolveColumns_(headers, aliasMap) {
  var cols = {};
  var normalized = headers.map(function (h) {
    return String(h || '').trim().toLowerCase().replace(/\s+/g, ' ');
  });

  Object.keys(aliasMap).forEach(function (field) {
    var aliases = aliasMap[field];
    cols[field] = -1;
    for (var a = 0; a < aliases.length; a++) {
      var target = aliases[a].toLowerCase();
      for (var c = 0; c < normalized.length; c++) {
        // Stop before Excel's duplicate AdvancedFilter block if we already passed column U (idx 20) in legacy layout
        if (normalized[c] === target) {
          cols[field] = c;
          break;
        }
      }
      if (cols[field] !== -1) break;
    }
  });
  return cols;
}

var JB_ALIASES = {
  id: ['id', 'id transaksi', 'trx_id'],
  no: ['no'],
  tanggal: ['tanggal', 'tgl'],
  invoice: ['invoice', 'no invoice'],
  invoiceSearch: ['invoice_pencarian'],
  idCif: ['id cif', 'no_cif', 'cif'],
  jenis: ['jenis', 'jual-beli', 'jual_beli'],
  noTlp: ['no tlp', 'no_tlp', 'telepon'],
  nama: ['nama customer', 'nama'],
  itemKe: ['item ke', 'qty item'],
  valas: ['valas', 'mata uang'],
  rate: ['rate', 'kurs'],
  qty: ['qty'],
  total: ['total', 'jumlah'],
  metode: ['metode bayar', 'metode'],
  transfer: ['transfer'],
  cash: ['cash'],
  idCifPenerima: ['id cif penerima', 'id cif pnrima'],
  noTlpPenerima: ['no tlp penerima', 'tlp pnrima'],
  namaPenerima: ['nama penerima'],
  kasir: ['kasir'],
  counter: ['counter'],
  thresholdStatus: ['status threshold'],
  wargaNegara: ['warga negara', 'warga'],
  alamat: ['alamat'],
  jenisNasabah: ['jenis nasabah', 'pelanggan'],
  tglUpdate: ['tgl update'],
  userUpdate: ['user update'],
  status: ['status']
};

/* ==================== SETTINGS & BOOTSTRAP ==================== */

function getProfile_() {
  var ss = getSS_();
  var profile = {};
  Object.keys(DEFAULT_PROFILE).forEach(function (k) { profile[k] = DEFAULT_PROFILE[k]; });

  // Read from menu sheet if present
  var mn = findSheet_(ss, SHEET_ALIASES.MENU);
  if (mn) {
    try {
      var pt = toStr_(mn.getRange('H2').getValue());
      var addr = toStr_(mn.getRange('I2').getValue());
      var tlp = toStr_(mn.getRange('J2').getValue());
      var kasir = toStr_(mn.getRange('H3').getValue());
      var counter = toStr_(mn.getRange('H4').getValue());
      var user = toStr_(mn.getRange('B12').getValue());
      if (pt) profile.ptName = pt;
      if (addr) profile.ptAddress = addr;
      if (tlp) profile.ptPhone = tlp;
      if (kasir) profile.kasir = kasir;
      if (counter) profile.counter = counter;
      if (user) profile.userLogin = user;
    } catch (e) {}
  }

  // Override with pengaturan_app sheet if present
  var cfg = findSheet_(ss, SHEET_ALIASES.SETTINGS);
  if (cfg && cfg.getLastRow() >= 2) {
    var rows = cfg.getRange(2, 1, cfg.getLastRow() - 1, 2).getValues();
    rows.forEach(function (r) {
      var k = toStr_(r[0]);
      if (k && k in profile) {
        var v = r[1];
        if (typeof DEFAULT_PROFILE[k] === 'number') {
          profile[k] = toNum_(v);
        } else {
          profile[k] = toStr_(v);
        }
      }
    });
  }
  return profile;
}

function getValasList_() {
  var ss = getSS_();
  var mn = findSheet_(ss, SHEET_ALIASES.MENU);
  if (!mn || mn.getLastRow() < 4) return DEFAULT_VALAS;

  var lastR = mn.getLastRow();
  var data = mn.getRange(4, 16, lastR - 3, 3).getValues();
  var list = [];
  for (var i = 0; i < data.length; i++) {
    var code = toStr_(data[i][1]);
    if (!code) break;
    list.push({
      no: toNum_(data[i][0]) || (i + 1),
      code: code,
      country: toStr_(data[i][2])
    });
  }
  return list.length > 0 ? list : DEFAULT_VALAS;
}

function saveSettings(newProfile) {
  var ss = getSS_();
  setupSheets();
  var cfg = findSheet_(ss, SHEET_ALIASES.SETTINGS);
  var merged = getProfile_();
  Object.keys(DEFAULT_PROFILE).forEach(function (k) {
    if (newProfile && newProfile[k] !== undefined) {
      merged[k] = typeof DEFAULT_PROFILE[k] === 'number' ? toNum_(newProfile[k]) : toStr_(newProfile[k]);
    }
  });
  var rows = Object.keys(DEFAULT_PROFILE).map(function (k) { return [k, merged[k]]; });
  cfg.clearContents();
  cfg.getRange(1, 1, 1, 2).setValues([['Key', 'Value']]);
  cfg.getRange(2, 1, rows.length, 2).setValues(rows);
  return { ok: true, profile: merged };
}

function getBootstrapData() {
  var ss = getSS_();
  var jb = findSheet_(ss, SHEET_ALIASES.JUAL_BELI);
  if (!jb) {
    setupSheets();
    jb = findSheet_(ss, SHEET_ALIASES.JUAL_BELI);
  }

  var profile = getProfile_();
  var valasList = getValasList_();
  var today = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd');
  var txData = getTransactions({ limit: 300 });
  var nextInv = generateNextInvoiceNumber_(jb, txData.totalRowCount);

  var todayBeli = 0;
  var todayJual = 0;
  var todayInvoices = 0;
  txData.invoices.forEach(function (inv) {
    if (inv.status === 'Batal') return;
    if (inv.tanggal === today) {
      todayInvoices++;
      if (inv.jenis === 'Beli') todayBeli += inv.totalRp;
      else if (inv.jenis === 'Jual') todayJual += inv.totalRp;
    }
  });

  return {
    profile: profile,
    valasList: valasList,
    activeSheetName: jb.getName(),
    today: today,
    nextInvoice: nextInv,
    stats: {
      todayBeli: todayBeli,
      todayJual: todayJual,
      todayInvoices: todayInvoices,
      totalInvoicesLoaded: txData.invoices.length
    },
    invoices: txData.invoices
  };
}

function generateNextInvoiceNumber_(jbSheet, rowCountOpt) {
  var rowCount = rowCountOpt !== undefined ? rowCountOpt : Math.max(0, jbSheet.getLastRow() - 1);
  var seq = rowCount + 1;
  var pad = ('0000' + seq).slice(-4);
  var stamp = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyMMddHHmm');
  return pad + stamp;
}

/* ==================== CUSTOMER HELPERS ==================== */

function getCustomerMap_() {
  var ss = getSS_();
  var cs = findSheet_(ss, SHEET_ALIASES.CUSTOMER);
  var byCif = {};
  var byPhone = {};
  var list = [];
  if (!cs || cs.getLastRow() < 3) return { byCif: byCif, byPhone: byPhone, list: list };

  // Find header row (row 2 in APV MC online.xlsm)
  var headerRow = 2;
  var row1 = cs.getRange(1, 1, 1, Math.min(25, cs.getLastColumn())).getValues()[0];
  if (toStr_(row1[0]).toLowerCase() === 'no' || toStr_(row1[5]).toLowerCase() === 'nama') {
    headerRow = 1;
  }

  var lastRow = cs.getLastRow();
  var lastCol = Math.min(23, cs.getLastColumn());
  if (lastRow <= headerRow) return { byCif: byCif, byPhone: byPhone, list: list };

  var values = cs.getRange(headerRow + 1, 1, lastRow - headerRow, lastCol).getValues();
  for (var i = 0; i < values.length; i++) {
    var r = values[i];
    var nama = toStr_(r[5]);
    var cif = toStr_(r[11]);
    var phone = toStr_(r[3]);
    if (!nama && !cif && !phone) continue;
    var kn = toStr_(r[2]);
    var obj = {
      rowIndex: headerRow + 1 + i,
      no: toNum_(r[0]),
      kn: kn,
      jenisNasabah: kn === '2' ? 'corporate' : 'personal',
      noTlp: phone,
      noTlp2: toStr_(r[4]),
      nama: nama,
      tempatLahir: toStr_(r[6]),
      tanggalLahir: toIsoDate_(r[7]),
      alamat: toStr_(r[8]),
      noKtp: toStr_(r[9]),
      selainKtp: toStr_(r[10]),
      idCif: cif,
      npwp: toStr_(r[12]),
      jenisKelamin: toStr_(r[14]),
      wargaNegara: toStr_(r[15]) || 'INDONESIA',
      pekerjaan: toStr_(r[16]),
      noRekening: toStr_(r[17])
    };
    list.push(obj);
    if (cif) byCif[cif.toUpperCase()] = obj;
    if (phone) byPhone[phone] = obj;
  }
  return { byCif: byCif, byPhone: byPhone, list: list };
}

function searchCustomers(query) {
  var q = toStr_(query).toLowerCase();
  var map = getCustomerMap_();
  if (!q) return map.list.slice(-30).reverse();
  var results = [];
  for (var i = 0; i < map.list.length; i++) {
    var c = map.list[i];
    if (
      c.nama.toLowerCase().indexOf(q) !== -1 ||
      c.noTlp.toLowerCase().indexOf(q) !== -1 ||
      c.idCif.toLowerCase().indexOf(q) !== -1 ||
      c.noKtp.toLowerCase().indexOf(q) !== -1
    ) {
      results.push(c);
      if (results.length >= 25) break;
    }
  }
  return results;
}

function getCustomerMonthlyTotal(idCif, refDateStr) {
  var cif = toStr_(idCif).toUpperCase();
  if (!cif) return { monthlyTotalRp: 0 };
  var monthPrefix = (refDateStr || Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd')).slice(0, 7);
  var tx = getTransactions({ dateFrom: monthPrefix + '-01', dateTo: monthPrefix + '-31', limit: 2000 });
  var total = 0;
  tx.invoices.forEach(function (inv) {
    if (inv.status === 'Batal') return;
    if (toStr_(inv.idCif).toUpperCase() === cif) {
      total += inv.totalRp;
    }
  });
  return { monthlyTotalRp: total };
}

function saveCustomer(cust) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ss = getSS_();
    var cs = findSheet_(ss, SHEET_ALIASES.CUSTOMER);
    if (!cs) {
      setupSheets();
      cs = findSheet_(ss, SHEET_ALIASES.CUSTOMER);
    }

    var map = getCustomerMap_();
    var nextNo = map.list.length + 1;
    var isCorp = toStr_(cust.jenisNasabah) === 'corporate' || toStr_(cust.kn) === '2';
    var kn = isCorp ? '2' : '1';
    var cif = toStr_(cust.idCif);
    if (!cif) {
      cif = (isCorp ? 'P-' : 'AMR-') + nextNo;
    }

    var now = new Date();
    var profile = getProfile_();
    var row = [
      nextNo,
      '1050394',
      kn,
      toStr_(cust.noTlp),
      toStr_(cust.noTlp2),
      toStr_(cust.nama).toUpperCase(),
      toStr_(cust.tempatLahir).toUpperCase(),
      toStr_(cust.tanggalLahir),
      toStr_(cust.alamat),
      toStr_(cust.noKtp),
      toStr_(cust.selainKtp),
      cif,
      toStr_(cust.npwp),
      '',
      toStr_(cust.jenisKelamin),
      toStr_(cust.wargaNegara || 'INDONESIA').toUpperCase(),
      toStr_(cust.pekerjaan).toUpperCase(),
      toStr_(cust.noRekening),
      '',
      now,
      profile.userLogin || 'kasir',
      '',
      ''
    ];
    cs.appendRow(row);

    return {
      ok: true,
      customer: {
        no: nextNo,
        kn: kn,
        jenisNasabah: isCorp ? 'corporate' : 'personal',
        noTlp: toStr_(cust.noTlp),
        nama: toStr_(cust.nama).toUpperCase(),
        alamat: toStr_(cust.alamat),
        noKtp: toStr_(cust.noKtp),
        idCif: cif,
        jenisKelamin: toStr_(cust.jenisKelamin),
        wargaNegara: toStr_(cust.wargaNegara || 'INDONESIA').toUpperCase(),
        pekerjaan: toStr_(cust.pekerjaan).toUpperCase()
      }
    };
  } finally {
    lock.releaseLock();
  }
}

/* ==================== TRANSACTIONS (SHEET "jual-beli") ==================== */

function getTransactions(filters) {
  filters = filters || {};
  var ss = getSS_();
  var jb = findSheet_(ss, SHEET_ALIASES.JUAL_BELI);
  if (!jb || jb.getLastRow() < 2) {
    return { invoices: [], totalRowCount: 0, sheetName: jb ? jb.getName() : 'jual-beli' };
  }

  var lastRow = jb.getLastRow();
  // Read up to column AB (28) to avoid legacy AdvancedFilter copy area starting at AD (30)
  var lastCol = Math.min(28, jb.getLastColumn());
  var raw = jb.getRange(1, 1, lastRow, lastCol).getValues();
  var headers = raw[0];
  var cols = resolveColumns_(headers, JB_ALIASES);
  var custMap = getCustomerMap_();
  var profile = getProfile_();

  var grouped = {};
  var order = [];

  for (var i = 1; i < raw.length; i++) {
    var r = raw[i];
    var invNo = toStr_(cols.invoice >= 0 ? r[cols.invoice] : '') || toStr_(cols.invoiceSearch >= 0 ? r[cols.invoiceSearch] : '');
    if (!invNo) continue;

    var valas = toStr_(cols.valas >= 0 ? r[cols.valas] : '');
    var rate = toNum_(cols.rate >= 0 ? r[cols.rate] : 0);
    var qty = toNum_(cols.qty >= 0 ? r[cols.qty] : 0);
    var lineTotal = toNum_(cols.total >= 0 ? r[cols.total] : 0);
    if (!lineTotal && rate && qty) lineTotal = Math.round(rate * qty);

    var idCif = toStr_(cols.idCif >= 0 ? r[cols.idCif] : '');
    var noTlp = toStr_(cols.noTlp >= 0 ? r[cols.noTlp] : '');
    var custInfo = (idCif && custMap.byCif[idCif.toUpperCase()]) || (noTlp && custMap.byPhone[noTlp]) || null;

    if (!grouped[invNo]) {
      var jenis = toStr_(cols.jenis >= 0 ? r[cols.jenis] : '') || 'Beli';
      // Normalize capitalization
      if (jenis.toLowerCase() === 'jual') jenis = 'Jual';
      else if (jenis.toLowerCase() === 'beli') jenis = 'Beli';

      var transferVal = toNum_(cols.transfer >= 0 ? r[cols.transfer] : 0);
      var cashVal = toNum_(cols.cash >= 0 ? r[cols.cash] : 0);

      grouped[invNo] = {
        id: toStr_(cols.id >= 0 ? r[cols.id] : '') || ('INV-' + invNo),
        invoice: invNo,
        tanggal: toIsoDate_(cols.tanggal >= 0 ? r[cols.tanggal] : ''),
        idCif: idCif,
        jenis: jenis,
        noTlp: noTlp || (custInfo ? custInfo.noTlp : ''),
        nama: toStr_(cols.nama >= 0 ? r[cols.nama] : '') || (custInfo ? custInfo.nama : ''),
        wargaNegara: toStr_(cols.wargaNegara >= 0 ? r[cols.wargaNegara] : '') || (custInfo ? custInfo.wargaNegara : 'INDONESIA'),
        alamat: toStr_(cols.alamat >= 0 ? r[cols.alamat] : '') || (custInfo ? custInfo.alamat : ''),
        pekerjaan: custInfo ? toStr_(custInfo.pekerjaan).toUpperCase() : '',
        jenisNasabah: toStr_(cols.jenisNasabah >= 0 ? r[cols.jenisNasabah] : '') || (custInfo ? custInfo.jenisNasabah : 'personal'),
        metode: toStr_(cols.metode >= 0 ? r[cols.metode] : ''),
        transfer: transferVal,
        cash: cashVal,
        idCifPenerima: toStr_(cols.idCifPenerima >= 0 ? r[cols.idCifPenerima] : '') || idCif,
        noTlpPenerima: toStr_(cols.noTlpPenerima >= 0 ? r[cols.noTlpPenerima] : '') || noTlp,
        namaPenerima: toStr_(cols.namaPenerima >= 0 ? r[cols.namaPenerima] : '') || toStr_(cols.nama >= 0 ? r[cols.nama] : '') || (custInfo ? custInfo.nama : ''),
        kasir: toStr_(cols.kasir >= 0 ? r[cols.kasir] : '') || profile.kasir,
        counter: toStr_(cols.counter >= 0 ? r[cols.counter] : '') || profile.counter,
        thresholdStatus: toStr_(cols.thresholdStatus >= 0 ? r[cols.thresholdStatus] : '') || 'Aman',
        status: toStr_(cols.status >= 0 ? r[cols.status] : '') || 'Aktif',
        userUpdate: toStr_(cols.userUpdate >= 0 ? r[cols.userUpdate] : ''),
        items: [],
        totalRp: 0,
        rowIndices: []
      };
      order.push(invNo);
    }

    var inv = grouped[invNo];
    inv.rowIndices.push(i + 1);

    // Merge fields in case header row vs item row split (legacy Excel VBA behavior)
    if (!inv.nama && cols.nama >= 0 && r[cols.nama]) inv.nama = toStr_(r[cols.nama]);
    if (!inv.noTlp && noTlp) inv.noTlp = noTlp;
    if (!inv.idCif && idCif) inv.idCif = idCif;
    if (!inv.tanggal && cols.tanggal >= 0 && r[cols.tanggal]) inv.tanggal = toIsoDate_(r[cols.tanggal]);
    if (cols.transfer >= 0 && toNum_(r[cols.transfer]) > 0 && inv.transfer === 0) inv.transfer = toNum_(r[cols.transfer]);
    if (cols.cash >= 0 && toNum_(r[cols.cash]) > 0 && inv.cash === 0) inv.cash = toNum_(r[cols.cash]);

    if (valas) {
      inv.items.push({
        id: toStr_(cols.id >= 0 ? r[cols.id] : ''),
        itemKe: toNum_(cols.itemKe >= 0 ? r[cols.itemKe] : 0) || (inv.items.length + 1),
        valas: valas,
        rate: rate,
        qty: qty,
        total: lineTotal
      });
      inv.totalRp += lineTotal;
    }
  }

  // Post-process payment method & filters
  var searchQ = toStr_(filters.search).toLowerCase();
  var dateFrom = toStr_(filters.dateFrom);
  var dateTo = toStr_(filters.dateTo);
  var jenisFilter = toStr_(filters.jenis);
  var valasFilter = toStr_(filters.valas).toLowerCase();
  var invoiceSet = null;
  if (filters.invoiceNumbers && filters.invoiceNumbers.length) {
    invoiceSet = {};
    filters.invoiceNumbers.forEach(function (no) { invoiceSet[toStr_(no)] = true; });
  }

  var result = [];
  // Iterate newest first
  for (var k = order.length - 1; k >= 0; k--) {
    var itemInv = grouped[order[k]];
    if (itemInv.items.length === 0) continue; // skip orphan non-item row

    if (!itemInv.metode) {
      if (itemInv.transfer > 0 && itemInv.cash > 0) itemInv.metode = 'Transfer Sebagian + Cash';
      else if (itemInv.transfer > 0) itemInv.metode = 'Transfer Full';
      else {
        itemInv.metode = 'Cash';
        if (itemInv.cash === 0) itemInv.cash = itemInv.totalRp;
      }
    }

    if (invoiceSet && !invoiceSet[itemInv.invoice]) continue;
    if (dateFrom && itemInv.tanggal && itemInv.tanggal < dateFrom) continue;
    if (dateTo && itemInv.tanggal && itemInv.tanggal > dateTo) continue;
    if (jenisFilter && jenisFilter !== 'Semua' && itemInv.jenis !== jenisFilter) continue;
    if (valasFilter) {
      var hasValas = itemInv.items.some(function (it) { return it.valas.toLowerCase().indexOf(valasFilter) !== -1; });
      if (!hasValas) continue;
    }
    if (searchQ) {
      var hay = [
        itemInv.invoice, itemInv.nama, itemInv.idCif, itemInv.noTlp,
        itemInv.items.map(function (it) { return it.valas; }).join(' ')
      ].join(' ').toLowerCase();
      if (hay.indexOf(searchQ) === -1) continue;
    }

    result.push(itemInv);
  }

  var limit = toNum_(filters.limit) || 500;
  return {
    invoices: result.slice(0, limit),
    totalMatched: result.length,
    totalRowCount: raw.length - 1,
    sheetName: jb.getName()
  };
}

function getInvoicesByNumbers(invoiceNumbers) {
  if (!invoiceNumbers || !invoiceNumbers.length) return [];
  var data = getTransactions({ invoiceNumbers: invoiceNumbers, limit: 500 });
  return data.invoices;
}

function saveTransaction(payload) {
  if (!payload || !payload.items || !payload.items.length) {
    throw new Error('Keranjang valas masih kosong.');
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = getSS_();
    var jb = findSheet_(ss, SHEET_ALIASES.JUAL_BELI);
    if (!jb) {
      setupSheets();
      jb = findSheet_(ss, SHEET_ALIASES.JUAL_BELI);
    }

    var profile = getProfile_();
    var headers = jb.getRange(1, 1, 1, jb.getLastColumn()).getValues()[0];
    var cols = resolveColumns_(headers, JB_ALIASES);
    var isEnhanced = cols.id >= 0 && cols.metode >= 0;

    var lastRow = jb.getLastRow();
    var baseSeq = Math.max(0, lastRow - 1);
    var invoiceNo = toStr_(payload.invoice) || generateNextInvoiceNumber_(jb, baseSeq);
    var tanggal = toIsoDate_(payload.tanggal) || Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd');
    var jenis = toStr_(payload.jenis) === 'Jual' ? 'Jual' : 'Beli';
    var totalRp = 0;

    var cleanItems = payload.items.map(function (it, idx) {
      var rate = toNum_(it.rate);
      var qty = toNum_(it.qty);
      var tot = Math.round(rate * qty);
      totalRp += tot;
      return {
        itemKe: idx + 1,
        valas: toStr_(it.valas),
        rate: rate,
        qty: qty,
        total: tot
      };
    });

    var metode = toStr_(payload.metode) || 'Cash';
    var transferAmt = 0;
    var cashAmt = totalRp;
    if (metode === 'Transfer Full') {
      transferAmt = totalRp;
      cashAmt = 0;
    } else if (metode === 'Transfer Sebagian + Cash') {
      transferAmt = Math.min(totalRp, Math.max(0, toNum_(payload.transfer)));
      cashAmt = Math.max(0, totalRp - transferAmt);
    }

    // Check threshold
    var monthlyPrior = payload.idCif ? getCustomerMonthlyTotal(payload.idCif, tanggal).monthlyTotalRp : 0;
    var thresholdStatus = (monthlyPrior + totalRp) > profile.thresholdRp ? 'Melebihi Threshold' : 'Aman';

    var nowStr = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');
    var kasir = toStr_(payload.kasir) || profile.kasir;
    var counter = toStr_(payload.counter) || profile.counter;
    var userUpdate = toStr_(payload.userUpdate) || profile.userLogin || kasir;
    var idCif = toStr_(payload.idCif);
    var noTlp = toStr_(payload.noTlp);
    var nama = toStr_(payload.nama);
    var warga = toStr_(payload.wargaNegara) || 'INDONESIA';
    var alamat = toStr_(payload.alamat);
    var jenisNasabah = toStr_(payload.jenisNasabah) || 'personal';
    var idCifPenerima = toStr_(payload.idCifPenerima) || idCif;
    var noTlpPenerima = toStr_(payload.noTlpPenerima) || noTlp;
    var namaPenerima = toStr_(payload.namaPenerima) || nama;

    var rowsToAppend = [];
    var trxStamp = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyMMddHHmmss');

    cleanItems.forEach(function (it, idx) {
      var rowNo = baseSeq + idx + 1;
      var rowId = 'TRX-' + trxStamp + '-' + ('00' + (idx + 1)).slice(-2);
      it.id = rowId;

      if (isEnhanced) {
        rowsToAppend.push([
          rowId, rowNo, tanggal, invoiceNo, idCif, jenis, noTlp, nama,
          it.itemKe, it.valas, it.rate, it.qty, it.total, metode,
          idx === 0 ? transferAmt : 0,
          idx === 0 ? cashAmt : 0,
          idCifPenerima, noTlpPenerima, namaPenerima, kasir, counter,
          thresholdStatus, warga, alamat, jenisNasabah, nowStr, userUpdate, 'Aktif'
        ]);
      } else {
        // Compatible with legacy 21-column APV MC online.xlsm sheet ("jual_beli")
        rowsToAppend.push([
          rowNo, tanggal, invoiceNo, invoiceNo, idCif, jenis, noTlp, nama,
          it.itemKe, it.valas, it.rate, it.qty, it.total,
          idCifPenerima, noTlpPenerima,
          idx === 0 ? transferAmt : 0,
          idx === 0 ? cashAmt : 0,
          noTlpPenerima, namaPenerima, nowStr, userUpdate
        ]);
      }
    });

    jb.getRange(lastRow + 1, 1, rowsToAppend.length, rowsToAppend[0].length).setValues(rowsToAppend);

    // Log transfer into rekening sheet if transfer > 0
    if (transferAmt > 0) {
      var rek = findSheet_(ss, SHEET_ALIASES.REKENING);
      if (rek) {
        var rekNo = Math.max(1, rek.getLastRow());
        var rekStatus = jenis === 'Beli' ? 'Keluar' : 'Masuk';
        rek.appendRow([rekNo, tanggal, invoiceNo, rekStatus, transferAmt, userUpdate, nowStr, userUpdate]);
      }
    }

    var savedInvoice = {
      id: 'INV-' + invoiceNo,
      invoice: invoiceNo,
      tanggal: tanggal,
      idCif: idCif,
      jenis: jenis,
      noTlp: noTlp,
      nama: nama,
      wargaNegara: warga,
      alamat: alamat,
      jenisNasabah: jenisNasabah,
      metode: metode,
      transfer: transferAmt,
      cash: cashAmt,
      idCifPenerima: idCifPenerima,
      noTlpPenerima: noTlpPenerima,
      namaPenerima: namaPenerima,
      kasir: kasir,
      counter: counter,
      thresholdStatus: thresholdStatus,
      status: 'Aktif',
      items: cleanItems,
      totalRp: totalRp
    };

    return {
      ok: true,
      invoice: savedInvoice,
      nextInvoice: generateNextInvoiceNumber_(jb, lastRow + rowsToAppend.length - 1)
    };
  } finally {
    lock.releaseLock();
  }
}

function voidInvoice(invoiceNo) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ss = getSS_();
    var jb = findSheet_(ss, SHEET_ALIASES.JUAL_BELI);
    if (!jb || jb.getLastRow() < 2) throw new Error('Sheet jual-beli kosong.');

    var lastRow = jb.getLastRow();
    var lastCol = Math.min(28, jb.getLastColumn());
    var headers = jb.getRange(1, 1, 1, lastCol).getValues()[0];
    var cols = resolveColumns_(headers, JB_ALIASES);
    var data = jb.getRange(2, 1, lastRow - 1, lastCol).getValues();

    var rowsMatched = [];
    for (var i = 0; i < data.length; i++) {
      var invA = cols.invoice >= 0 ? toStr_(data[i][cols.invoice]) : '';
      var invB = cols.invoiceSearch >= 0 ? toStr_(data[i][cols.invoiceSearch]) : '';
      if (invA === invoiceNo || invB === invoiceNo) {
        rowsMatched.push(i + 2);
      }
    }
    if (!rowsMatched.length) throw new Error('Invoice ' + invoiceNo + ' tidak ditemukan.');

    if (cols.status >= 0) {
      rowsMatched.forEach(function (rIdx) {
        jb.getRange(rIdx, cols.status + 1).setValue('Batal');
      });
      return { ok: true, mode: 'void', invoice: invoiceNo };
    } else {
      // Legacy sheet without Status column: delete from bottom up
      rowsMatched.sort(function (a, b) { return b - a; }).forEach(function (rIdx) {
        jb.deleteRow(rIdx);
      });
      return { ok: true, mode: 'deleted', invoice: invoiceNo };
    }
  } finally {
    lock.releaseLock();
  }
}
