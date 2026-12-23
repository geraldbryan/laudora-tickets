/**
 * Laudora 2027 ticketing backend (Google Apps Script, bound to the ticket Google Sheet).
 *
 * - Public web app API used by the static site (GitHub Pages).
 * - Orders, categories and settings live in the spreadsheet.
 * - Payments through InterActive QRIS (default) or Midtrans Snap, chosen by payment_provider;
 *   confirmation by notification + status API.
 * - Paid orders get an email ticket with a QR code (sent from the deploying account).
 *
 * Secrets: INTERACTIVE_APIKEY and MIDTRANS_SERVER_KEY are kept in Script Properties (menu Laudora),
 * never in the sheet or the repository.
 */

var SHEET = { settings: 'Pengaturan', cats: 'Kategori', orders: 'Pesanan' };

var ORDER_COLS = ['Kode', 'Waktu pesan', 'Nama', 'Email', 'WhatsApp', 'Rincian', 'Jumlah', 'Total',
  'Status', 'Metode bayar', 'Waktu bayar', 'Email terkirim', 'Sudah masuk', 'Waktu masuk',
  'Token', 'No. transaksi', 'Link bayar', 'Data tiket', 'Catatan',
  'QRIS invoice', 'QRIS konten']; // only ever append: existing sheets rely on the order

var ST = { PENDING: 'MENUNGGU', PAID: 'LUNAS', EXPIRED: 'KEDALUWARSA', CANCELLED: 'DIBATALKAN', FAILED: 'GAGAL' };

var DEFAULT_SETTINGS = [
  ['event_name', 'Laudora 2027', 'Nama acara'],
  ['title', 'CALLED', 'Judul konser'],
  ['subtitle', 'The Journey to Holiness', 'Sub judul'],
  ['tagline', 'The same light. Different paths. One call.', 'Kalimat kunci'],
  ['organizer', 'Paduan Suara OMK St. Laurensius Deo Gratias', 'Penyelenggara'],
  ['date', '2027-07-31', 'Tanggal konser (YYYY-MM-DD)'],
  ['time', '19.30 WIB', 'Jam konser'],
  ['venue', 'Gereja Santa Perawan Maria Benteng Gading', 'Tempat'],
  ['capacity', 1000, 'Kapasitas total kursi'],
  ['max_per_order', 10, 'Maksimal tiket per pesanan'],
  ['hold_minutes', 60, 'Batas waktu pembayaran (menit), khusus Midtrans. InterActive QRIS selalu 30 menit.'],
  ['sales_open', false, 'TRUE = penjualan dibuka untuk umum'],
  ['checkin_pin', '', 'PIN untuk halaman check-in di pintu masuk'],
  ['contact_whatsapp', '', 'Nomor WhatsApp panitia, format 62812xxxx'],
  ['email_from_name', 'Laudora 2027 · Deo Gratias', 'Nama pengirim email tiket'],
  ['site_url', '', 'Alamat situs tiket, contoh https://namaakun.github.io/laudora-tickets/'],
  ['payment_provider', 'interactive', 'interactive (QRIS InterActive) atau midtrans'],
  ['interactive_mid', '', 'mID merchant InterActive QRIS'],
  ['midtrans_env', 'sandbox', 'sandbox (uji coba) atau production'],
  ['midtrans_client_key', '', 'Client key Midtrans (boleh publik)'],
  ['enabled_payments', '', 'Kosongkan = semua metode aktif di dashboard Midtrans. Contoh: other_qris,bca_va,bni_va,bri_va,credit_card']
];

var DEFAULT_CATS = [
  ['gold', 'Gold', 250000, '', 'Area depan, paling dekat dengan panggung', true, 1],
  ['silver', 'Silver', 175000, '', 'Area tengah dan belakang', true, 2]
];

/* ------------------------------------------------------------------ menu & setup */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Laudora')
    .addItem('Siapkan sheet', 'setup')
    .addItem('Atur kunci InterActive QRIS', 'setQrisKeys')
    .addItem('Atur kunci Midtrans', 'setKeys')
    .addSeparator()
    .addItem('Sinkronkan pembayaran sekarang', 'reconcile')
    .addItem('Kirim ulang tiket (baris terpilih)', 'resendSelected')
    .addToUi();
}

function setup() {
  var ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone('Asia/Jakarta');

  var st = ss.getSheetByName(SHEET.settings) || ss.insertSheet(SHEET.settings, 0);
  if (st.getLastRow() === 0) {
    st.getRange(1, 1, 1, 3).setValues([['Kunci', 'Nilai', 'Keterangan']]);
    var rows = DEFAULT_SETTINGS.map(function (r) { return r.slice(); });
    rows.forEach(function (r) { if (r[0] === 'checkin_pin') r[1] = String(100000 + Math.floor(Math.random() * 900000)); });
    st.getRange(2, 1, rows.length, 3).setValues(rows);
    st.getRange('B:B').setNumberFormat('@');
    st.setColumnWidth(1, 170); st.setColumnWidth(2, 360); st.setColumnWidth(3, 460);
  } else {
    var have = st.getRange(2, 1, Math.max(1, st.getLastRow() - 1), 1).getValues().map(function (r) { return r[0]; });
    DEFAULT_SETTINGS.forEach(function (r) { if (have.indexOf(r[0]) < 0) st.appendRow(r); });
  }
  styleHeader(st, 3);

  var ct = ss.getSheetByName(SHEET.cats) || ss.insertSheet(SHEET.cats, 1);
  if (ct.getLastRow() === 0) {
    ct.getRange(1, 1, 1, 7).setValues([['ID', 'Nama', 'Harga', 'Kuota', 'Keterangan', 'Aktif', 'Urutan']]);
    ct.getRange(2, 1, DEFAULT_CATS.length, 7).setValues(DEFAULT_CATS);
    ct.getRange('C:C').setNumberFormat('#,##0');
    ct.getRange(2, 6, 50, 1).insertCheckboxes();
    ct.setColumnWidth(5, 340);
  }
  styleHeader(ct, 7);

  var ot = ss.getSheetByName(SHEET.orders) || ss.insertSheet(SHEET.orders, 2);
  if (ot.getLastRow() === 0) {
    ot.getRange(1, 1, 1, ORDER_COLS.length).setValues([ORDER_COLS]);
    ot.getRange('B:B').setNumberFormat('dd/MM/yyyy HH:mm');
    ot.getRange('K:K').setNumberFormat('dd/MM/yyyy HH:mm');
    ot.getRange('L:L').setNumberFormat('dd/MM/yyyy HH:mm');
    ot.getRange('N:N').setNumberFormat('dd/MM/yyyy HH:mm');
    ot.getRange('H:H').setNumberFormat('#,##0');
    var rule = SpreadsheetApp.newDataValidation().requireValueInList([ST.PENDING, ST.PAID, ST.EXPIRED, ST.CANCELLED, ST.FAILED], true).build();
    ot.getRange(2, 9, 5000, 1).setDataValidation(rule);
    ot.hideColumns(15, ORDER_COLS.length - 14);
  } else {
    ot.getRange(1, 1, 1, ORDER_COLS.length).setValues([ORDER_COLS]); // adds columns introduced later
  }
  styleHeader(ot, ORDER_COLS.length);

  var blank = ss.getSheetByName('Sheet1') || ss.getSheetByName('Lembar1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 3) ss.deleteSheet(blank);

  var hasTrigger = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'reconcile'; });
  if (!hasTrigger) ScriptApp.newTrigger('reconcile').timeBased().everyMinutes(5).create();

  clearCache();
  try {
    SpreadsheetApp.getUi().alert('Laudora siap',
      'Sheet sudah disiapkan.\n\nLangkah berikutnya:\n1. Menu Laudora → Atur kunci InterActive QRIS.\n2. Isi site_url, contact_whatsapp dan cek harga di tab Kategori.\n3. Ubah sales_open menjadi TRUE saat penjualan dibuka.\n\nPIN check-in ada di tab Pengaturan.',
      SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) { /* run from editor */ }
}

function styleHeader(sheet, n) {
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, n).setFontWeight('bold').setBackground('#1f1c2c').setFontColor('#ffffff');
}

function setKeys() {
  var ui = SpreadsheetApp.getUi();
  var a = ui.prompt('Server key Midtrans', 'Tempel SERVER KEY dari dashboard Midtrans (Settings → Access keys). Disimpan aman di Script Properties, tidak di sheet.', ui.ButtonSet.OK_CANCEL);
  if (a.getSelectedButton() !== ui.Button.OK) return;
  var sk = a.getResponseText().trim();
  if (sk) PropertiesService.getScriptProperties().setProperty('MIDTRANS_SERVER_KEY', sk);
  var b = ui.prompt('Client key Midtrans', 'Tempel CLIENT KEY (dipakai di halaman pembayaran).', ui.ButtonSet.OK_CANCEL);
  if (b.getSelectedButton() === ui.Button.OK && b.getResponseText().trim()) setSetting('midtrans_client_key', b.getResponseText().trim());
  var env = /^SB-/.test(sk) ? 'sandbox' : (sk ? 'production' : null);
  if (env) { setSetting('midtrans_env', env); setSetting('payment_provider', 'midtrans'); }
  clearCache();
  ui.alert('Tersimpan', 'Kunci Midtrans tersimpan' + (env ? ' (mode ' + env + ')' : '') + '.\n\nJangan lupa atur Payment Notification URL di dashboard Midtrans ke URL web app ini.', ui.ButtonSet.OK);
}

function setQrisKeys() {
  var ui = SpreadsheetApp.getUi(), props = PropertiesService.getScriptProperties();
  var a = ui.prompt('APIKEY InterActive QRIS', 'Tempel APIKEY dari email aktivasi Open API InterActive. Disimpan aman di Script Properties, tidak di sheet.', ui.ButtonSet.OK_CANCEL);
  if (a.getSelectedButton() !== ui.Button.OK) return;
  if (a.getResponseText().trim()) props.setProperty('INTERACTIVE_APIKEY', a.getResponseText().trim());
  var b = ui.prompt('mID InterActive QRIS', 'Isi mID (angka, bukan NMID yang diawali "ID").', ui.ButtonSet.OK_CANCEL);
  if (b.getSelectedButton() !== ui.Button.OK) return;
  var mid = b.getResponseText().trim();
  if (mid && !/^\d+$/.test(mid)) { ui.alert('mID harus berupa angka. NMID (diawali "ID") tidak bisa dipakai di sini.'); return; }
  if (mid) setSetting('interactive_mid', mid);
  setSetting('payment_provider', 'interactive');
  clearCache();
  ui.alert('Tersimpan', 'Kunci InterActive QRIS tersimpan.\n\nMinta InterActive mengatur URL webhook ke URL web app ini (berakhiran /exec).', ui.ButtonSet.OK);
}

/* ------------------------------------------------------------------ web app */

function doGet(e) {
  var p = (e && e.parameter) || {};
  try {
    if (p.action === 'config') return out(publicConfig());
    if (p.action === 'order') return out(orderPublic(findOrder(p.code), p.token, false));
    return out({ ok: true, service: 'laudora-tickets' });
  } catch (err) { return out({ error: msg(err) }); }
}

function doPost(e) {
  var body = {};
  try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (x) { return out({ error: 'Permintaan tidak valid.' }); }
  try {
    if (body.transaction_status && body.order_id) return out(handleNotification(body));
    if (body.invoice && body.qris_status) return out(handleQrisWebhook(body));
    switch (body.action) {
      case 'create': return out(createOrder(body));
      case 'verify': return out(verifyOrder(body.code, body.token, body.manual === true));
      case 'checkin': return out(checkin(body));
      default: return out({ error: 'Aksi tidak dikenal.' });
    }
  } catch (err) { return out({ error: msg(err) }); }
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function msg(err) { return String((err && err.message) || err); }
function fail(text) { throw new Error(text); }

/* ------------------------------------------------------------------ settings & categories */

var _settings = null;
function settings() {
  if (_settings) return _settings;
  var sh = SpreadsheetApp.getActive().getSheetByName(SHEET.settings);
  if (!sh) fail('Sheet belum disiapkan. Jalankan menu Laudora → Siapkan sheet.');
  var s = {};
  sh.getDataRange().getValues().slice(1).forEach(function (r) { if (r[0]) s[String(r[0]).trim()] = r[1]; });
  s.capacity = num(s.capacity, 1000);
  s.max_per_order = num(s.max_per_order, 10);
  s.payment_provider = String(s.payment_provider || 'interactive').trim().toLowerCase() === 'midtrans' ? 'midtrans' : 'interactive';
  s.interactive_mid = String(s.interactive_mid || '').trim();
  s.hold_minutes = s.payment_provider === 'interactive' ? QRIS_MINUTES : Math.max(15, num(s.hold_minutes, 60));
  s.sales_open = s.sales_open === true || String(s.sales_open).toUpperCase() === 'TRUE';
  s.midtrans_env = String(s.midtrans_env || 'sandbox').trim().toLowerCase() === 'production' ? 'production' : 'sandbox';
  if (s.site_url && !/\/$/.test(s.site_url)) s.site_url += '/';
  _settings = s;
  return s;
}
function setSetting(key, value) {
  var sh = SpreadsheetApp.getActive().getSheetByName(SHEET.settings);
  var vals = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  for (var i = 1; i < vals.length; i++) if (vals[i][0] === key) { sh.getRange(i + 1, 2).setValue(value); _settings = null; return; }
  sh.appendRow([key, value, '']); _settings = null;
}
function num(v, d) { var n = Number(v); return isFinite(n) && v !== '' && v !== null ? n : d; }

function categories() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SHEET.cats);
  return sh.getDataRange().getValues().slice(1)
    .filter(function (r) { return r[0] && r[1]; })
    .map(function (r) {
      return { id: String(r[0]).trim(), name: String(r[1]).trim(), price: Math.max(0, num(r[2], 0)),
        quota: r[3] === '' || r[3] === null ? null : Math.max(0, Math.floor(num(r[3], 0))),
        perks: String(r[4] || ''), active: r[5] === true || String(r[5]).toUpperCase() === 'TRUE', order: num(r[6], 99) };
    })
    .sort(function (a, b) { return a.order - b.order; });
}

/* ------------------------------------------------------------------ orders sheet helpers */

function ordersSheet() { return SpreadsheetApp.getActive().getSheetByName(SHEET.orders); }
function col(name) { return ORDER_COLS.indexOf(name) + 1; }

function readOrders() {
  var sh = ordersSheet(), last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, ORDER_COLS.length).getValues().map(function (r, i) { return rowObj(r, i + 2); });
}
function rowObj(r, rowNum) {
  var o = { row: rowNum };
  ORDER_COLS.forEach(function (c, i) { o[c] = r[i]; });
  o.items = parseItems(o['Data tiket'], o['Jumlah']);
  return o;
}
function parseItems(json, qty) {
  if (json) { try { var v = JSON.parse(json); if (v && typeof v === 'object') return v; } catch (e) { } }
  var n = Math.floor(num(qty, 0));
  return n > 0 ? { _manual: n } : {};
}
function findOrder(code) {
  code = String(code || '').trim().toUpperCase();
  if (!/^[A-Z0-9]{4,12}$/.test(code)) return null;
  var sh = ordersSheet();
  var hit = sh.getRange(1, 1, Math.max(1, sh.getLastRow()), 1).createTextFinder(code).matchEntireCell(true).findNext();
  if (!hit || hit.getRow() < 2) return null;
  return rowObj(sh.getRange(hit.getRow(), 1, 1, ORDER_COLS.length).getValues()[0], hit.getRow());
}
function findBy(column, value) {
  var sh = ordersSheet();
  var c = col(column);
  var hit = sh.getRange(1, c, Math.max(1, sh.getLastRow()), 1).createTextFinder(String(value)).matchEntireCell(true).findNext();
  if (!hit || hit.getRow() < 2) return null;
  return rowObj(sh.getRange(hit.getRow(), 1, 1, ORDER_COLS.length).getValues()[0], hit.getRow());
}
function setCells(rowNum, values) {
  var sh = ordersSheet();
  Object.keys(values).forEach(function (k) { sh.getRange(rowNum, col(k)).setValue(values[k]); });
}
function qtyOf(items) { return Object.keys(items || {}).reduce(function (a, k) { return a + Math.max(0, Math.floor(num(items[k], 0))); }, 0); }
function itemsLabel(items, cats) {
  var by = {}; (cats || categories()).forEach(function (c) { by[c.id] = c.name; });
  return Object.keys(items || {}).filter(function (k) { return items[k] > 0; })
    .map(function (k) { return (k === '_manual' ? 'Tiket' : (by[k] || k)) + ' × ' + items[k]; }).join(', ');
}

/** Tickets that count against capacity: paid, or pending inside the payment window. */
function usage(orders, s) {
  var u = { all: 0, by: {}, paid: 0, pending: 0 }, holdMs = s.hold_minutes * 60000, now = Date.now();
  orders.forEach(function (o) {
    var st = String(o['Status']).trim().toUpperCase();
    var t = o['Waktu pesan'] instanceof Date ? o['Waktu pesan'].getTime() : 0;
    var live = st === ST.PAID || (st === ST.PENDING && now - t < holdMs + 5 * 60000);
    if (!live) return;
    Object.keys(o.items).forEach(function (k) {
      var n = Math.max(0, Math.floor(num(o.items[k], 0)));
      u.by[k] = (u.by[k] || 0) + n; u.all += n;
      if (st === ST.PAID) u.paid += n; else u.pending += n;
    });
  });
  return u;
}
function available(cat, u, s) {
  var cap = Math.max(0, s.capacity - u.all);
  return cat.quota === null ? cap : Math.max(0, Math.min(cat.quota - (u.by[cat.id] || 0), cap));
}

/* ------------------------------------------------------------------ public config */

function clearCache() { CacheService.getScriptCache().remove('config'); }

function publicConfig() {
  var cache = CacheService.getScriptCache(), hit = cache.get('config');
  if (hit) return JSON.parse(hit);
  var s = settings(), cats = categories().filter(function (c) { return c.active; }), u = usage(readOrders(), s);
  var cfg = {
    event: { name: s.event_name, title: s.title, subtitle: s.subtitle, tagline: s.tagline, organizer: s.organizer,
      date: fmtIsoDate(s.date), time: s.time, venue: s.venue, whatsapp: String(s.contact_whatsapp || '').replace(/\D/g, '') },
    salesOpen: s.sales_open, maxPerOrder: s.max_per_order, holdMinutes: s.hold_minutes,
    capacityLeft: Math.max(0, s.capacity - u.all),
    categories: cats.map(function (c) { return { id: c.id, name: c.name, price: c.price, perks: c.perks, quota: c.quota, available: available(c, u, s) }; }),
    payment: { provider: s.payment_provider, ready: paymentReady(s),
      clientKey: String(s.midtrans_client_key || ''), snapUrl: s.midtrans_env === 'production' ? 'https://app.midtrans.com/snap/snap.js' : 'https://app.sandbox.midtrans.com/snap/snap.js',
      sandbox: s.payment_provider === 'midtrans' && s.midtrans_env !== 'production' }
  };
  cache.put('config', JSON.stringify(cfg), 15);
  return cfg;
}
function paymentReady(s) {
  var props = PropertiesService.getScriptProperties();
  return s.payment_provider === 'interactive'
    ? !!(props.getProperty('INTERACTIVE_APIKEY') && s.interactive_mid)
    : !!(props.getProperty('MIDTRANS_SERVER_KEY') && s.midtrans_client_key);
}
function fmtIsoDate(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Jakarta', 'yyyy-MM-dd');
  return String(v || '');
}

/* ------------------------------------------------------------------ create order */

function createOrder(b) {
  var s = settings();
  if (!s.sales_open) fail('Penjualan tiket belum dibuka.');
  var name = clean(b.name, 80), email = clean(b.email, 120).toLowerCase(), phone = clean(b.phone, 24);
  if (name.length < 2) fail('Isi nama lengkap.');
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email)) fail('Alamat email tidak valid.');
  if (phone.replace(/\D/g, '').length < 8) fail('Isi nomor WhatsApp yang bisa dihubungi.');

  var cats = categories().filter(function (c) { return c.active; }), byId = {};
  cats.forEach(function (c) { byId[c.id] = c; });
  var items = {}, total = 0;
  Object.keys(b.items || {}).forEach(function (k) {
    var n = Math.floor(num(b.items[k], 0));
    if (n > 0 && byId[k]) { items[k] = n; total += n * byId[k].price; }
  });
  var qty = qtyOf(items);
  if (!qty) fail('Pilih minimal satu tiket.');
  if (qty > s.max_per_order) fail('Maksimal ' + s.max_per_order + ' tiket per pesanan.');

  var serverKey = PropertiesService.getScriptProperties().getProperty('MIDTRANS_SERVER_KEY');
  if (total > 0 && !paymentReady(s)) fail('Pembayaran belum disiapkan panitia. Coba lagi nanti.');

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) fail('Banyak yang sedang memesan. Coba lagi beberapa detik lagi.');
  var code, token, midId, rowNum;
  try {
    var orders = readOrders(), u = usage(orders, s);
    Object.keys(items).forEach(function (k) {
      var left = available(byId[k], u, s);
      if (items[k] > left) fail(left ? 'Tiket ' + byId[k].name + ' tinggal ' + left + '.' : 'Tiket ' + byId[k].name + ' sudah habis.');
    });
    var used = {}; orders.forEach(function (o) { used[o['Kode']] = 1; });
    do { code = randomCode(6); } while (used[code]);
    token = randomCode(10).toLowerCase();
    midId = 'LDR-' + code + '-' + Utilities.formatDate(new Date(), 'Asia/Jakarta', 'MMddHHmm');
    var row = ORDER_COLS.map(function (c) {
      switch (c) {
        case 'Kode': return code; case 'Waktu pesan': return new Date(); case 'Nama': return name;
        case 'Email': return email; case 'WhatsApp': return "'" + phone; case 'Rincian': return itemsLabel(items, cats);
        case 'Jumlah': return qty; case 'Total': return total; case 'Status': return ST.PENDING;
        case 'Sudah masuk': return 0; case 'Token': return token; case 'No. transaksi': return midId;
        case 'Data tiket': return JSON.stringify(items); default: return '';
      }
    });
    ordersSheet().appendRow(row);
    rowNum = ordersSheet().getLastRow();
    SpreadsheetApp.flush();
    clearCache();
  } finally { lock.releaseLock(); }

  if (total === 0) {
    markPaid(findOrder(code), 'gratis', new Date());
    return { code: code, token: token, free: true };
  }

  try {
    if (s.payment_provider === 'interactive') {
      var inv = qrisCreate(s, midId, total);
      setCells(rowNum, { 'QRIS invoice': "'" + inv.qris_invoiceid, 'QRIS konten': "'" + inv.qris_content });
      return { code: code, token: token, qris: true };
    }
    var snap = snapTransaction(s, serverKey, {
      transaction_details: { order_id: midId, gross_amount: total },
      item_details: Object.keys(items).map(function (k) { return { id: k, price: byId[k].price, quantity: items[k], name: (s.event_name + ' ' + byId[k].name).slice(0, 50) }; }),
      customer_details: { first_name: name.slice(0, 50), email: email, phone: phone },
      expiry: { unit: 'minute', duration: s.hold_minutes },
      callbacks: s.site_url ? { finish: s.site_url + 'tiket.html?c=' + code + '&t=' + token } : undefined,
      enabled_payments: s.enabled_payments ? String(s.enabled_payments).split(',').map(function (x) { return x.trim(); }).filter(String) : undefined
    });
    setCells(rowNum, { 'Link bayar': snap.redirect_url });
    return { code: code, token: token, snapToken: snap.token, redirectUrl: snap.redirect_url };
  } catch (err) {
    setCells(rowNum, { 'Status': ST.FAILED, 'Catatan': 'Gagal membuat pembayaran: ' + msg(err) });
    clearCache();
    fail('Pembayaran tidak bisa dibuat saat ini. Coba lagi sebentar lagi.');
  }
}
function clean(v, n) { return String(v || '').replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, n); }
function randomCode(n) {
  var A = 'ACDEFGHJKMNPQRTUVWXY34679', s = '';
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Math.random() + Date.now());
  for (var i = 0; i < n; i++) s += A[(bytes[i] + 256) % A.length];
  return s;
}

/* ------------------------------------------------------------------ InterActive QRIS (docs: https://qris.online/api-doc/) */

var QRIS_API = 'https://qris.interactive.co.id/restapi/qris/';
var QRIS_MINUTES = 30;       // fixed by InterActive
var QRIS_GRACE_MINUTES = 3;  // wait this long after expiry before trusting "unpaid"
var QRIS_GAP_SECONDS = 75;   // InterActive may block an APIKEY that checks one invoice too often (max 30x, 60 s apart)

function qrisGet(file, params) {
  var res;
  // The APIKEY is part of the URL, and UrlFetchApp errors quote the URL: never pass them on.
  try {
    res = UrlFetchApp.fetch(QRIS_API + file + '?' + Object.keys(params).map(function (k) { return k + '=' + encodeURIComponent(params[k]); }).join('&'),
      { method: 'get', muteHttpExceptions: true });
  } catch (e) { throw new Error('InterActive tidak bisa dihubungi.'); }
  try { return JSON.parse(res.getContentText()) || {}; } catch (e) { throw new Error('InterActive: jawaban tidak dikenal (HTTP ' + res.getResponseCode() + ').'); }
}
function qrisKey() { return PropertiesService.getScriptProperties().getProperty('INTERACTIVE_APIKEY'); }

function qrisCreate(s, trxNumber, total) {
  var r = qrisGet('show_qris.php', { 'do': 'create-invoice', apikey: qrisKey(), mID: s.interactive_mid,
    cliTrxNumber: trxNumber, cliTrxAmount: Math.round(total), useTip: 'no' });
  var d = r.data || {};
  if (r.status !== 'success' || !d.qris_content || !d.qris_invoiceid) throw new Error('InterActive menolak permintaan. Periksa APIKEY, mID dan nominal.');
  return d;
}

/** 'paid' data, false when InterActive says unpaid, null when the answer is unclear. */
function qrisCheck(s, o) {
  var t = o['Waktu pesan'].getTime(), day = function (ms) { return Utilities.formatDate(new Date(ms), 'Asia/Jakarta', 'yyyy-MM-dd'); };
  // The API wants the payment date, which is the next day for orders placed just before midnight.
  var dates = [day(t)], end = day(Math.min(Date.now(), t + (QRIS_MINUTES + 5) * 60000));
  if (end !== dates[0]) dates.push(end);
  var unpaid = 0;
  for (var i = 0; i < dates.length; i++) {
    var r = qrisGet('checkpaid_qris.php', { 'do': 'checkStatus', apikey: qrisKey(), mID: s.interactive_mid,
      invid: o['QRIS invoice'], trxvalue: Math.round(num(o['Total'], 0)), trxdate: dates[i] });
    var d = r.data || {};
    if (r.status === 'success' && d.qris_status === 'paid') return d;
    if (d.qris_status === 'unpaid') unpaid++;
  }
  return unpaid === dates.length ? false : null;
}

function qrisDue(o, gapSeconds) {
  var last = Number(CacheService.getScriptCache().get('qris-' + o['QRIS invoice']) || 0);
  return Date.now() - last >= gapSeconds * 1000;
}

/** Bring one QRIS order in line with InterActive. Call with the script lock held. */
function syncQris(o, gapSeconds) {
  var st = String(o['Status']).toUpperCase();
  // A payment confirmed late must still produce a ticket, so expired orders are checked too.
  if ((st !== ST.PENDING && st !== ST.EXPIRED) || !(o['Waktu pesan'] instanceof Date) || !qrisKey() || !qrisDue(o, gapSeconds)) return o;
  CacheService.getScriptCache().put('qris-' + o['QRIS invoice'], String(Date.now()), 3600);
  var paid = null;
  try { paid = qrisCheck(settings(), o); } catch (e) { return o; }
  if (paid) {
    if (st === ST.EXPIRED) setCells(o.row, { 'Catatan': 'Pembayaran terkonfirmasi setelah pesanan kedaluwarsa. Cek kapasitas.' });
    markPaid(o, 'QRIS' + (paid.qris_payment_methodby ? ' ' + paid.qris_payment_methodby : ''), new Date());
  } else if (paid === false && st === ST.PENDING && Date.now() - o['Waktu pesan'].getTime() > (QRIS_MINUTES + QRIS_GRACE_MINUTES) * 60000) {
    setCells(o.row, { 'Status': ST.EXPIRED }); clearCache();
  } else return o;
  return findOrder(o['Kode']);
}

/** The webhook is unsigned, so it only triggers a check against the status API. */
function handleQrisWebhook(n) {
  if (String(n.qris_status).toLowerCase() !== 'success' || !/^\d{1,20}$/.test(String(n.invoice))) return { ok: true };
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false };
  try {
    var o = findBy('QRIS invoice', n.invoice);
    if (o) syncQris(o, 10);
  } finally { lock.releaseLock(); }
  return { ok: true };
}

/* ------------------------------------------------------------------ Midtrans */

function mtAuth(serverKey) { return 'Basic ' + Utilities.base64Encode(serverKey + ':'); }
function snapTransaction(s, serverKey, payload) {
  var url = s.midtrans_env === 'production' ? 'https://app.midtrans.com/snap/v1/transactions' : 'https://app.sandbox.midtrans.com/snap/v1/transactions';
  var res = UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: mtAuth(serverKey), Accept: 'application/json' }, payload: JSON.stringify(payload) });
  var code = res.getResponseCode(), body = JSON.parse(res.getContentText() || '{}');
  if (code >= 300 || !body.token) throw new Error('Midtrans ' + code + ': ' + (body.error_messages || []).join('; '));
  return body;
}
function midtransStatus(midId) {
  var s = settings(), key = PropertiesService.getScriptProperties().getProperty('MIDTRANS_SERVER_KEY');
  if (!key || !midId) return null;
  var base = s.midtrans_env === 'production' ? 'https://api.midtrans.com' : 'https://api.sandbox.midtrans.com';
  var res = UrlFetchApp.fetch(base + '/v2/' + encodeURIComponent(midId) + '/status',
    { method: 'get', muteHttpExceptions: true, headers: { Authorization: mtAuth(key), Accept: 'application/json' } });
  var body = {}; try { body = JSON.parse(res.getContentText() || '{}'); } catch (e) { }
  if (String(body.status_code) === '404') return { missing: true };
  return body;
}

/** Bring one order in line with Midtrans. Returns the fresh order. */
function syncOrder(o) {
  if (!o || String(o['Status']).toUpperCase() !== ST.PENDING || !o['No. transaksi']) return o;
  var r = midtransStatus(o['No. transaksi']);
  if (!r || r.missing || !r.transaction_status) return o;
  var ts = r.transaction_status, fraud = r.fraud_status;
  if (Number(r.gross_amount) && Math.round(Number(r.gross_amount)) !== Math.round(num(o['Total'], 0))) {
    setCells(o.row, { 'Catatan': 'Jumlah bayar tidak cocok: ' + r.gross_amount }); return findOrder(o['Kode']);
  }
  if (ts === 'settlement' || (ts === 'capture' && (!fraud || fraud === 'accept'))) {
    markPaid(o, r.payment_type || '', r.settlement_time ? new Date(r.settlement_time.replace(' ', 'T') + '+07:00') : new Date());
  } else if (ts === 'expire') {
    setCells(o.row, { 'Status': ST.EXPIRED }); clearCache();
  } else if (ts === 'cancel' || ts === 'deny' || ts === 'failure') {
    setCells(o.row, { 'Status': ts === 'cancel' ? ST.CANCELLED : ST.FAILED, 'Catatan': 'Midtrans: ' + ts }); clearCache();
  }
  return findOrder(o['Kode']);
}

function handleNotification(n) {
  var key = PropertiesService.getScriptProperties().getProperty('MIDTRANS_SERVER_KEY');
  if (!key) return { ok: false };
  var raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_512, String(n.order_id) + String(n.status_code) + String(n.gross_amount) + key, Utilities.Charset.UTF_8);
  var hex = raw.map(function (b) { var h = ((b + 256) % 256).toString(16); return h.length === 1 ? '0' + h : h; }).join('');
  if (hex !== String(n.signature_key)) return { ok: false, error: 'signature' };
  var lock = LockService.getScriptLock(); lock.tryLock(20000);
  try { syncOrder(findBy('No. transaksi', n.order_id)); } finally { try { lock.releaseLock(); } catch (e) { } }
  return { ok: true };
}

function markPaid(o, method, when) {
  if (!o) return;
  setCells(o.row, { 'Status': ST.PAID, 'Metode bayar': method || o['Metode bayar'] || '', 'Waktu bayar': when || new Date() });
  clearCache();
  var fresh = findOrder(o['Kode']);
  if (fresh && !fresh['Email terkirim']) sendTicket(fresh);
}

/* ------------------------------------------------------------------ public order / verify / check-in */

function orderPublic(o, token, full) {
  if (!o || (!full && String(o['Token']) !== String(token || ''))) fail('Pesanan tidak ditemukan.');
  var s = settings(), st = String(o['Status']).toUpperCase(), cats = categories(), by = {};
  cats.forEach(function (c) { by[c.id] = c.name; });
  var t = o['Waktu pesan'] instanceof Date ? o['Waktu pesan'].getTime() : 0;
  return {
    code: o['Kode'], token: full ? o['Token'] : undefined, name: o['Nama'], email: maskEmail(o['Email']),
    status: st, statusLabel: ({ MENUNGGU: 'Menunggu pembayaran', LUNAS: 'Lunas', KEDALUWARSA: 'Kedaluwarsa', DIBATALKAN: 'Dibatalkan', GAGAL: 'Gagal' })[st] || st,
    items: Object.keys(o.items).map(function (k) { return { name: k === '_manual' ? 'Tiket' : (by[k] || k), qty: o.items[k] }; }),
    qty: qtyOf(o.items) || num(o['Jumlah'], 0), total: num(o['Total'], 0),
    checkedIn: Math.floor(num(o['Sudah masuk'], 0)),
    qris: st === ST.PENDING && t && Date.now() < t + QRIS_MINUTES * 60000 ? String(o['QRIS konten'] || '') : '',
    payUrl: st === ST.PENDING ? (o['Link bayar'] || '') : '',
    payBy: st === ST.PENDING && t ? new Date(t + (o['QRIS invoice'] ? QRIS_MINUTES : s.hold_minutes) * 60000).toISOString() : '',
    emailed: !!o['Email terkirim'],
    qr: st === ST.PAID ? qrText(o) : ''
  };
}
function maskEmail(e) { e = String(e || ''); var i = e.indexOf('@'); return i > 1 ? e[0] + '•••' + e.slice(i - 1) : e; }
function qrText(o) { return 'LAUDORA:' + o['Kode'] + ':' + o['Token']; }

function verifyOrder(code, token, manual) {
  var o = findOrder(code);
  if (!o || String(o['Token']) !== String(token || '')) fail('Pesanan tidak ditemukan.');
  var gap = manual ? 20 : QRIS_GAP_SECONDS;
  if (String(o['Status']).toUpperCase() === ST.PENDING && (!o['QRIS invoice'] || qrisDue(o, gap))) {
    var lock = LockService.getScriptLock();
    if (lock.tryLock(15000)) {
      try { o = findOrder(code); o = o['QRIS invoice'] ? syncQris(o, gap) : syncOrder(o); } finally { lock.releaseLock(); }
    }
  }
  return orderPublic(o, token, false);
}

function checkin(b) {
  var s = settings();
  if (!s.checkin_pin || String(b.pin || '') !== String(s.checkin_pin)) fail('PIN salah.');
  var code = String(b.code || '').trim(), token = null;
  var m = /^LAUDORA:([A-Z0-9]+):([a-z0-9]+)$/i.exec(code);
  if (m) { code = m[1]; token = m[2].toLowerCase(); }
  var lock = LockService.getScriptLock(); lock.tryLock(15000);
  try {
    var o = findOrder(code);
    if (!o) fail('Kode tiket tidak ditemukan.');
    if (token && String(o['Token']) !== token) fail('QR tidak cocok dengan pesanan ini.');
    var qty = qtyOf(o.items) || num(o['Jumlah'], 0), inN = Math.floor(num(o['Sudah masuk'], 0)), add = Math.floor(num(b.admit, 0));
    if (add && String(o['Status']).toUpperCase() !== ST.PAID) fail('Tiket ini belum lunas.');
    if (add) {
      inN = Math.max(0, Math.min(qty, add < 0 ? 0 : inN + add));
      setCells(o.row, { 'Sudah masuk': inN, 'Waktu masuk': new Date() });
      o = findOrder(o['Kode']);
    }
    var pub = orderPublic(o, null, true);
    pub.token = undefined; pub.email = o['Email']; pub.phone = String(o['WhatsApp'] || '');
    return pub;
  } finally { try { lock.releaseLock(); } catch (e) { } }
}

/* ------------------------------------------------------------------ ticket email */

function sendTicket(o) {
  if (!o || !o['Email']) return false;
  var s = settings();
  if (!o['Kode'] || !o['Token']) {
    var code = o['Kode'] || randomCode(6), token = o['Token'] || randomCode(10).toLowerCase();
    setCells(o.row, { 'Kode': code, 'Token': token }); o['Kode'] = code; o['Token'] = token;
  }
  var qr = qrcode(0, 'M'); qr.addData(qrText(o)); qr.make();
  var dataUrl = qr.createDataURL(8, 4);
  var blob = Utilities.newBlob(Utilities.base64Decode(dataUrl.split(',')[1]), 'image/gif', 'tiket-' + o['Kode'] + '.gif');
  var qty = qtyOf(o.items) || num(o['Jumlah'], 0);
  var label = o['Rincian'] || itemsLabel(o.items);
  var link = s.site_url ? s.site_url + 'tiket.html?c=' + o['Kode'] + '&t=' + o['Token'] : '';
  var dateTxt = prettyDate(s.date);
  var html =
    '<div style="background:#f6f4fa;padding:28px 12px;font-family:Helvetica,Arial,sans-serif;color:#1f1c2c">' +
    '<table role="presentation" width="100%" style="max-width:520px;margin:0 auto;background:#ffffff;border-radius:18px;overflow:hidden;border-collapse:collapse">' +
    '<tr><td style="background:#1f1c2c;color:#ffffff;padding:28px 28px 22px">' +
    '<div style="font-size:13px;color:#cfc8e6">' + esc(s.organizer) + '</div>' +
    '<div style="font-family:Georgia,serif;font-size:34px;line-height:1.1;margin-top:8px">' + esc(s.title) + '</div>' +
    '<div style="font-family:Georgia,serif;font-style:italic;font-size:18px;color:#e9e4f7;margin-top:4px">' + esc(s.subtitle) + '</div>' +
    '<div style="font-size:14px;color:#cfc8e6;margin-top:16px">' + esc(s.event_name) + ' · ' + esc(dateTxt) + ' · ' + esc(s.time) + '<br>' + esc(s.venue) + '</div>' +
    '</td></tr>' +
    '<tr><td style="padding:26px 28px 6px">' +
    '<p style="margin:0 0 6px;font-size:16px">Halo ' + esc(o['Nama']) + ',</p>' +
    '<p style="margin:0;font-size:15px;line-height:1.6;color:#4d4862">Pembayaran kamu sudah kami terima. Ini e-tiket untuk <b>' + qty + ' orang</b>. Tunjukkan QR ini di pintu masuk; satu QR berlaku untuk seluruh rombongan dalam pesanan.</p>' +
    '</td></tr>' +
    '<tr><td align="center" style="padding:18px 28px 6px"><img src="cid:qr" width="220" height="220" alt="QR tiket ' + esc(o['Kode']) + '" style="display:block;width:220px;height:220px"></td></tr>' +
    '<tr><td align="center" style="padding:0 28px 18px"><div style="font-family:Georgia,serif;font-size:30px;letter-spacing:4px">' + esc(o['Kode']) + '</div><div style="font-size:13px;color:#7a7590">Kode tiket</div></td></tr>' +
    '<tr><td style="padding:0 28px"><table role="presentation" width="100%" style="border-top:1px solid #ece9f2;font-size:15px">' +
    '<tr><td style="padding:12px 0;color:#7a7590">Tiket</td><td align="right" style="padding:12px 0">' + esc(label) + '</td></tr>' +
    '<tr><td style="padding:0 0 12px;color:#7a7590">Tempat duduk</td><td align="right" style="padding:0 0 12px">Bebas sesuai area kategori</td></tr>' +
    '<tr><td style="padding:0 0 12px;color:#7a7590">Total</td><td align="right" style="padding:0 0 12px">Rp ' + Number(num(o['Total'], 0)).toLocaleString('id-ID') + '</td></tr>' +
    '</table></td></tr>' +
    (link ? '<tr><td align="center" style="padding:10px 28px 26px"><a href="' + esc(link) + '" style="display:inline-block;background:#2a37c9;color:#ffffff;text-decoration:none;padding:12px 22px;border-radius:10px;font-weight:bold">Buka e-tiket</a></td></tr>' : '') +
    '<tr><td style="padding:16px 28px 26px;font-size:13px;color:#7a7590;border-top:1px solid #ece9f2">Datang lebih awal untuk memilih tempat duduk.' +
    (s.contact_whatsapp ? ' Pertanyaan: WhatsApp +' + esc(String(s.contact_whatsapp).replace(/\D/g, '')) + '.' : '') + '</td></tr>' +
    '</table></div>';
  var text = 'Halo ' + o['Nama'] + ',\n\nPembayaran kamu sudah diterima.\n' + s.event_name + ' — ' + s.title + ': ' + s.subtitle + '\n' + dateTxt + ', ' + s.time + '\n' + s.venue +
    '\n\nKode tiket: ' + o['Kode'] + '\nTiket: ' + label + ' (' + qty + ' orang)\n' + (link ? '\nE-tiket: ' + link + '\n' : '') + '\nTunjukkan QR atau kode ini di pintu masuk.';
  MailApp.sendEmail({ to: String(o['Email']), subject: 'E-tiket ' + s.event_name + ' · ' + o['Kode'], body: text, htmlBody: html,
    name: s.email_from_name || s.event_name, inlineImages: { qr: blob }, attachments: [blob] });
  setCells(o.row, { 'Email terkirim': new Date() });
  return true;
}
function esc(v) { return String(v == null ? '' : v).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
function prettyDate(v) {
  var d = v instanceof Date ? v : (function () { var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(v || '')); return m ? new Date(+m[1], m[2] - 1, +m[3]) : null; })();
  if (!d) return String(v || '');
  var days = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
  var months = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
  return days[d.getDay()] + ', ' + d.getDate() + ' ' + months[d.getMonth()] + ' ' + d.getFullYear();
}

/* ------------------------------------------------------------------ background sync (every 5 minutes) */

function reconcile() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;
  var s = settings(), now = Date.now(), holdMs = s.hold_minutes * 60000, mailed = 0;
  try {
    readOrders().forEach(function (o) {
      var st = String(o['Status']).trim().toUpperCase();
      var t = o['Waktu pesan'] instanceof Date ? o['Waktu pesan'].getTime() : now;
      if (st === ST.PENDING && o['QRIS invoice']) {
        var q = syncQris(o, QRIS_GAP_SECONDS);
        if (String(q['Status']).toUpperCase() === ST.PENDING && now - t > 3 * 3600000) {
          setCells(o.row, { 'Status': ST.EXPIRED, 'Catatan': 'Status bayar tidak bisa dipastikan. Cek invoice ' + o['QRIS invoice'] + ' di dashboard InterActive.' }); clearCache();
        }
      } else if (st === ST.PENDING && o['No. transaksi']) {
        var fresh = syncOrder(o);
        if (fresh && String(fresh['Status']).toUpperCase() === ST.PENDING && now - t > holdMs + 30 * 60000) {
          setCells(o.row, { 'Status': ST.EXPIRED }); clearCache();
        }
      } else if (st === ST.PAID && !o['Email terkirim'] && o['Email'] && mailed < 40) {
        if (!o['Waktu bayar']) setCells(o.row, { 'Waktu bayar': new Date() });
        if (sendTicket(o)) mailed++;
      }
    });
  } finally { lock.releaseLock(); }
}

function resendSelected() {
  var ui = SpreadsheetApp.getUi(), sh = SpreadsheetApp.getActiveSheet();
  if (sh.getName() !== SHEET.orders) { ui.alert('Pilih baris di tab ' + SHEET.orders + ' dulu.'); return; }
  var r = sh.getActiveRange().getRow();
  if (r < 2) { ui.alert('Pilih baris pesanan, bukan judul kolom.'); return; }
  var o = rowObj(sh.getRange(r, 1, 1, ORDER_COLS.length).getValues()[0], r);
  if (String(o['Status']).toUpperCase() !== ST.PAID) { ui.alert('Tiket hanya dikirim untuk pesanan berstatus ' + ST.PAID + '.'); return; }
  sendTicket(o);
  ui.alert('Tiket ' + o['Kode'] + ' dikirim ulang ke ' + o['Email'] + '.');
}
