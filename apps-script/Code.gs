/**
 * DASHBOARD SALES MONITORING RA
 * Sumber data : export "Item DSR Report" yang di-paste / di-upload ke Google Sheet setiap hari.
 * File        : Code.gs (Google Apps Script)
 */

// ================== KONFIGURASI ==================
var CONFIG = {
  SPREADSHEET_ID: '1kxOZ6nkkkFkGQprSROHNUHNL0BUYYYUN7O8t9GD7-co',
  DATA_SHEETS: ['Sheet1'],   // boleh lebih dari satu sheet, mis. ['Sheet1','Desember']
  TARGET_SHEET: 'TARGET',    // opsional: kolom Bulan (yyyy-MM) | Location | Target
  TIMEZONE: 'Asia/Jakarta',
  DASHBOARD_TITLE: 'Sales Monitoring RA',
  REMOVE_DUPLICATES: true,   // abaikan baris ganda jika laporan hari yang sama ter-paste 2x
  UPLOAD_SHEET: 'Sheet1',    // sheet tujuan tombol Upload DSR
  UPLOAD_PIN: '',            // isi mis. '1234' agar upload wajib PIN; kosong = tanpa PIN
  ACCESS_KEY: ''             // kunci akses website GitHub Pages; kosong = siapa pun yang punya URL API bisa membaca data
};

// Nama header persis seperti di file ItemDSRReport
var H = {
  orderNo: 'Order No', invoice: 'Invoice No', orderDate: 'Order Date',
  billStatus: 'Bill Status', trxType: 'Transaction Type', sku: 'SKU Code',
  skuName: 'Sku Name', cat3: 'Category Lv.3', cat4: 'Category Lv.4',
  brand: 'Brand', location: 'Location', qty: 'Quantity', price: 'Sale Price',
  sales: 'Sales Person', gross: 'Gross Amount', promoName: 'Promotion Name',
  disc: 'Discount Amount', net: 'Net Amount', phone: 'Customer Phone'
};

// ================== WEB APP ==================
/**
 * Tanpa parameter  -> tampilkan dashboard versi Apps Script (Index.html).
 * ?action=data     -> JSON untuk website GitHub Pages (parameter: start, end, key).
 */
function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.action) {
    return handleApi_(function () {
      checkKey_(p.key);
      if (p.action === 'data') return getDashboardData(p.start || '', p.end || '');
      if (p.action === 'ping') return { ok: true, title: CONFIG.DASHBOARD_TITLE };
      throw new Error('Action tidak dikenal: ' + p.action);
    });
  }
  var t = HtmlService.createTemplateFromFile('Index');
  t.title = CONFIG.DASHBOARD_TITLE;
  return t.evaluate()
    .setTitle(CONFIG.DASHBOARD_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Upload DSR dari website GitHub Pages.
 * Body dikirim sebagai text/plain berisi JSON: {action:'upload', key, values, fileName, pin}
 * (text/plain dipakai agar browser tidak mengirim preflight CORS yang tidak didukung Apps Script).
 */
function doPost(e) {
  return handleApi_(function () {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    checkKey_(body.key);
    if (body.action === 'upload') return uploadDSR(body.values, body.fileName, body.pin);
    throw new Error('Action tidak dikenal: ' + body.action);
  });
}

function handleApi_(fn) {
  var out;
  try { out = { ok: true, data: fn() }; }
  catch (err) { out = { ok: false, error: String(err && err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function checkKey_(key) {
  if (CONFIG.ACCESS_KEY && String(key || '') !== String(CONFIG.ACCESS_KEY)) {
    throw new Error('KUNCI_SALAH: Kunci akses salah atau belum diisi.');
  }
}

/**
 * Dipanggil dari Index.html (Apps Script) dan dari API ?action=data (website GitHub Pages).
 * startStr / endStr format 'yyyy-MM-dd' (boleh kosong -> otomatis awal bulan s/d tanggal data terakhir).
 * Baris dikirim dalam bentuk array ringkas agar cepat:
 * [0 tanggal, 1 jam, 2 invoice, 3 location, 4 cat3, 5 cat4, 6 sku, 7 skuName, 8 salesPerson,
 *  9 qty, 10 gross, 11 discount, 12 net, 13 promoName, 14 trxType, 15 billStatus, 16 brand, 17 isMember(0/1)]
 */
function getDashboardData(startStr, endStr) {
  var all = readAllRows_();
  var minDate = null, maxDate = null;
  all.forEach(function (r) {
    if (!minDate || r[0] < minDate) minDate = r[0];
    if (!maxDate || r[0] > maxDate) maxDate = r[0];
  });

  if (!endStr) endStr = maxDate || today_();
  if (!startStr) startStr = endStr.substring(0, 8) + '01';
  if (startStr > endStr) { var tmp = startStr; startStr = endStr; endStr = tmp; }

  var rows = all.filter(function (r) { return r[0] >= startStr && r[0] <= endStr; });

  return {
    rows: rows,
    start: startStr,
    end: endStr,
    minDate: minDate,
    maxDate: maxDate,
    totalRowsInSheet: all.length,
    targets: readTargets_(),
    uploadPinRequired: !!CONFIG.UPLOAD_PIN,
    updatedAt: Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd MMM yyyy HH:mm')
  };
}

// ================== PEMBACAAN DATA ==================
function readAllRows_() {
  var ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  var out = [];
  var seen = {};

  CONFIG.DATA_SHEETS.forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return;
    var values = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();

    var idx = null;          // peta kolom dari header terakhir yang ditemukan
    var blockKeys = {};      // hitung kemunculan per blok untuk deteksi duplikat

    for (var i = 0; i < values.length; i++) {
      var row = values[i];

      // 1) Deteksi baris header (bisa muncul berkali-kali jika laporan di-paste bertumpuk)
      if (isHeaderRow_(row)) {
        idx = buildIndex_(row);
        blockKeys = {};
        continue;
      }
      if (!idx) continue; // baris judul laporan (PT..., Location:, From Date:) diabaikan

      // 2) Lewati baris kosong & baris TOTAL
      var inv = str_(row[idx.invoice]);
      var ordNo = str_(row[idx.orderNo]);
      var dateCell = row[idx.orderDate];
      if (!inv && !ordNo) continue;
      if (String(dateCell).toUpperCase().indexOf('TOTAL') > -1) continue;

      var dt = parseDate_(dateCell);
      if (!dt) continue;

      var sku = str_(row[idx.sku]);
      var trxKey = inv || ordNo;

      // 3) Deteksi duplikat (laporan hari yang sama di-paste ulang)
      if (CONFIG.REMOVE_DUPLICATES) {
        var base = trxKey + '|' + sku;
        blockKeys[base] = (blockKeys[base] || 0) + 1;
        var key = base + '|' + blockKeys[base];  // baris ke-n SKU yang sama dalam 1 invoice
        if (seen[key]) continue;
        seen[key] = true;
      }

      out.push([
        dt.date,
        dt.hour,
        trxKey,
        str_(row[idx.location]) || '(Tanpa Lokasi)',
        str_(row[idx.cat3]) || '(Lainnya)',
        str_(row[idx.cat4]) || '(Lainnya)',
        sku,
        str_(row[idx.skuName]),
        str_(row[idx.sales]) || '(Tanpa Nama)',
        num_(row[idx.qty]),
        num_(row[idx.gross]),
        num_(row[idx.disc]),
        num_(row[idx.net]),
        str_(row[idx.promoName]),
        str_(row[idx.trxType]),
        str_(row[idx.billStatus]),
        str_(row[idx.brand]),
        str_(row[idx.phone]) ? 1 : 0
      ]);
    }
  });
  return out;
}

function isHeaderRow_(row) {
  var hasOrder = false, hasNet = false;
  for (var c = 0; c < row.length; c++) {
    var v = String(row[c]).trim().toLowerCase();
    if (v === 'order no') hasOrder = true;
    if (v === 'net amount') hasNet = true;
  }
  return hasOrder && hasNet;
}

function buildIndex_(row) {
  var map = {};
  for (var c = 0; c < row.length; c++) map[String(row[c]).trim().toLowerCase()] = c;
  var idx = {};
  Object.keys(H).forEach(function (k) {
    var c = map[H[k].toLowerCase()];
    idx[k] = (c === undefined) ? -1 : c;
  });
  return idx;
}

function readTargets_() {
  var ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  var sh = ss.getSheetByName(CONFIG.TARGET_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  var v = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
  var out = [];
  v.forEach(function (r) {
    if (r[0] === '' || r[2] === '') return;
    var month = (r[0] instanceof Date)
      ? Utilities.formatDate(r[0], CONFIG.TIMEZONE, 'yyyy-MM')
      : String(r[0]).trim().substring(0, 7);
    out.push({ month: month, location: str_(r[1]), target: num_(r[2]) });
  });
  return out;
}

// ================== UPLOAD FILE DSR ==================
/**
 * Dipanggil dari tombol "Upload DSR" di Index.html.
 * values  : isi sheet pertama file DSR (array 2 dimensi) yang sudah dibaca di browser.
 * Yang ditulis ke sheet: baris header + baris data. Baris judul & TOTAL dibuang.
 * Invoice yang sudah ada di sheet dilewati, jadi upload file yang sama 2x tidak menggandakan data.
 */
function uploadDSR(values, fileName, pin) {
  if (CONFIG.UPLOAD_PIN && String(pin || '') !== String(CONFIG.UPLOAD_PIN)) {
    throw new Error('PIN upload salah.');
  }
  if (!values || !values.length) throw new Error('File kosong.');

  // Cari baris header
  var h = -1;
  for (var i = 0; i < values.length; i++) { if (isHeaderRow_(values[i])) { h = i; break; } }
  if (h < 0) throw new Error('Header tidak ditemukan. Pastikan file adalah Item DSR Report (ada kolom Order No dan Net Amount).');

  var header = values[h];
  var idx = buildIndex_(header);
  if (idx.invoice < 0 || idx.orderDate < 0) throw new Error('Kolom Invoice No / Order Date tidak ditemukan.');

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    // Invoice yang sudah ada di sheet
    var existing = {};
    readAllRows_().forEach(function (r) { existing[r[2]] = true; });

    var data = [], skipped = 0, dates = {};
    for (var j = h + 1; j < values.length; j++) {
      var row = values[j];
      if (isHeaderRow_(row)) continue;
      var inv = str_(row[idx.invoice]) || str_(row[idx.orderNo]);
      var dc = row[idx.orderDate];
      if (!inv || String(dc).toUpperCase().indexOf('TOTAL') > -1) continue;
      var dt = parseDate_(dc);
      if (!dt) continue;
      if (existing[inv]) { skipped++; continue; }
      dates[dt.date] = true;
      data.push(row);
    }

    if (!data.length) {
      return { added: 0, skipped: skipped, dates: [], fileName: fileName,
               message: skipped ? 'Semua transaksi di file ini sudah ada di sheet. Tidak ada data baru.' : 'Tidak ada baris data di file ini.' };
    }

    var width = header.length;
    var block = [header].concat(data).map(function (r) {
      var out = [];
      for (var c = 0; c < width; c++) out.push(r[c] === null || r[c] === undefined ? '' : r[c]);
      return out;
    });

    var ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    var sh = ss.getSheetByName(CONFIG.UPLOAD_SHEET) || ss.insertSheet(CONFIG.UPLOAD_SHEET);
    var start = sh.getLastRow() + 1;
    if (sh.getMaxColumns() < width) sh.insertColumnsAfter(sh.getMaxColumns(), width - sh.getMaxColumns());
    // Simpan Invoice No & Order Date sebagai teks agar tidak diubah otomatis oleh Sheets
    sh.getRange(start, idx.invoice + 1, block.length, 1).setNumberFormat('@');
    sh.getRange(start, idx.orderDate + 1, block.length, 1).setNumberFormat('@');
    sh.getRange(start, 1, block.length, width).setValues(block);
    sh.getRange(start, 1, 1, width).setFontWeight('bold').setBackground('#e8f3ed');
    SpreadsheetApp.flush();

    return { added: data.length, skipped: skipped, dates: Object.keys(dates).sort(), fileName: fileName,
             message: data.length + ' baris ditambahkan' + (skipped ? ', ' + skipped + ' baris dilewati (invoice sudah ada)' : '') + '.' };
  } finally {
    lock.releaseLock();
  }
}

// ================== HELPER ==================
function str_(v) {
  if (v === null || v === undefined) return '';
  return String(v).trim();
}

/** Angka dari sel: mendukung number asli, "134500.0", "134.500", "134.500,50", "Rp 134.500" */
function num_(v) {
  if (typeof v === 'number') return v;
  var s = str_(v).replace(/rp/i, '').replace(/\s/g, '');
  if (!s) return 0;
  if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)) s = s.replace(/\./g, '').replace(',', '.'); // format Indonesia
  else if (/^-?\d{1,3}(,\d{3})+(\.\d+)?$/.test(s)) s = s.replace(/,/g, '');               // format US
  else s = s.replace(',', '.');
  var n = parseFloat(s);
  return isNaN(n) ? 0 : n;
}

/** Tanggal dari sel: Date asli, "2026-12-16 09:34:41.103", atau "16/12/2026 09:34" */
function parseDate_(v) {
  if (v instanceof Date && !isNaN(v)) {
    return {
      date: Utilities.formatDate(v, CONFIG.TIMEZONE, 'yyyy-MM-dd'),
      hour: Number(Utilities.formatDate(v, CONFIG.TIMEZONE, 'H'))
    };
  }
  var s = str_(v);
  var m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T](\d{1,2}))?/);
  if (m) return { date: m[1] + '-' + pad_(m[2]) + '-' + pad_(m[3]), hour: m[4] ? Number(m[4]) : 0 };
  m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})(?:\s+(\d{1,2}))?/);
  if (m) return { date: m[3] + '-' + pad_(m[2]) + '-' + pad_(m[1]), hour: m[4] ? Number(m[4]) : 0 };
  return null;
}
function pad_(x) { x = String(x); return x.length < 2 ? '0' + x : x; }
function today_() { return Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd'); }

// ================== UTILITAS OPSIONAL ==================
/** Jalankan sekali dari editor untuk mengecek data terbaca dengan benar (lihat Execution log). */
function testBacaData() {
  var rows = readAllRows_();
  Logger.log('Jumlah baris terbaca: ' + rows.length);
  Logger.log('Contoh baris pertama: ' + JSON.stringify(rows[0]));
  var net = rows.reduce(function (a, r) { return a + r[12]; }, 0);
  Logger.log('Total Net Amount: ' + net);
}
