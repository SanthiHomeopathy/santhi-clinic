/**
 * Santhi Homeopathy – Liv-Detox Liver Care Kit order system
 * Google Apps Script back end (paste into the Apps Script editor of a Google Sheet)
 *
 * What it does
 *  1. doPost        – receives orders from the website form, saves them to the "Orders" sheet,
 *                     emails the clinic, and returns the Order ID to the website.
 *  2. onStatusEdit  – when you change Status to "Paid", records the paid date and (if set up)
 *                     tells Meta a sale happened (Conversions API). No health details are sent.
 *                     When you change Status to "Dispatched", records the dispatch date.
 *  3. dailyDigest   – every morning at about 8 AM, emails you: new orders to call,
 *                     payments pending, follow-ups and refills due.
 *
 * First-time setup: run setup() once from the editor (see SETUP-GUIDE).
 */

// ===================== SETTINGS =====================
const CONFIG = {
  SHEET_NAME: 'Orders',
  ALERT_EMAIL: 'santhihomoeocare@gmail.com',
  CLINIC_NAME: 'Santhi Homeopathy Clinic',
  CLINIC_PHONE: '9514212336',
  UPI_ID: '9514212336-1@okbizaxis',
  OFFER_PRICE: 899,
  CURRENCY: 'INR',
  ORDER_PREFIX: 'SHC-LK-',
  PAGE_URL: 'https://santhihomeopathy.github.io/santhi-clinic/liver-kit.html',
  GRAPH_API_VERSION: 'v21.0',
  // Meta Pixel ID and Conversions API token are stored in Script Properties
  // (Project Settings → Script properties): META_PIXEL_ID and META_CAPI_TOKEN.
  // Leave them empty until the pixel is created; everything else still works.
};

// ===================== KITS =====================
// One line per kit. To launch a new kit: add a line here, copy the order page,
// and set KIT: '<code>' in that page's settings. Order IDs become SHC-<code>-0001.
// followups: leave null to use the standard plan (FOLLOWUPS in AppServer.gs),
// or give a list like [{ code: 'W1', day: 7, label: 'Week 1 check-in' }, ...].
const KITS = {
  LK: { name: 'Liv-Detox Liver Care Kit', short: 'Liv-Detox Kit', price: 899, mrp: 1000, page: 'liver-kit.html', followups: null }
  // , XX: { name: 'New Kit full name', short: 'New Kit', price: 999, mrp: 1200, page: 'new-kit.html', followups: null }
};
const DEFAULT_KIT = 'LK';

// Where an order added by hand in the app came from, and what Meta is told (Conversions API action_source).
const CHANNELS = {
  whatsapp:  { label: 'WhatsApp',           action: 'chat' },
  phone:     { label: 'Phone call',         action: 'phone_call' },
  instagram: { label: 'Instagram DM',       action: 'chat' },
  messenger: { label: 'Facebook Messenger', action: 'chat' },
  walkin:    { label: 'Walk-in',            action: 'physical_store' },
  referral:  { label: 'Referral',           action: 'other' },
  other:     { label: 'Other',              action: 'other' }
};
function kitCode_(code) { code = String(code || '').toUpperCase(); return KITS[code] ? code : DEFAULT_KIT; }
function kit_(code) { return KITS[kitCode_(code)]; }
/** Kit code of an order: Kit column, else from the order ID (SHC-LK-0001), else the default. */
function orderKit_(kitCell, orderId) {
  if (kitCell && KITS[String(kitCell)]) return String(kitCell);
  const m = String(orderId || '').match(/^SHC-([A-Z0-9]+)-\d+$/);
  return m && KITS[m[1]] ? m[1] : DEFAULT_KIT;
}

const HEADERS = [
  'Order ID', 'Order date', 'Name', 'Phone', 'District', 'Pincode', 'Address',
  'Age', 'Gender', 'Current medicines', 'Preferred call time',
  'Status', 'Amount (₹)', 'Paid date', 'Dispatch date', 'Courier / tracking', 'Notes',
  'Source', 'Campaign', 'Ad', 'fbc', 'fbp', 'Browser', 'Meta sale sent'
];

const STATUSES = ['New', 'Called', 'Payment pending', 'Paid', 'Dispatched', 'Delivered', 'Not suitable', 'Cancelled'];

// Column numbers (1-based) used below
const COL = {};
HEADERS.forEach(function (h, i) { COL[h] = i + 1; });

// ===================== SETUP =====================
function setup() {
  const ss = ss_();
  let sh = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sh) sh = ss.insertSheet(CONFIG.SHEET_NAME);

  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
    .setFontWeight('bold').setBackground('#011862').setFontColor('#ffffff').setWrap(true);
  sh.setFrozenRows(1);
  sh.setFrozenColumns(3);

  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(STATUSES, true).setAllowInvalid(false).build();
  sh.getRange(2, COL['Status'], sh.getMaxRows() - 1, 1).setDataValidation(statusRule);

  // Status colours
  const rng = sh.getRange(2, COL['Status'], sh.getMaxRows() - 1, 1);
  const colours = { 'New': '#fff3cd', 'Payment pending': '#ffe0b2', 'Paid': '#c8e6c9',
    'Dispatched': '#bbdefb', 'Delivered': '#e0e0e0', 'Not suitable': '#f8d7da', 'Cancelled': '#f8d7da' };
  const rules = Object.keys(colours).map(function (s) {
    return SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(s)
      .setBackground(colours[s]).setRanges([rng]).build();
  });
  sh.setConditionalFormatRules(rules);

  sh.getRange(2, COL['Phone'], sh.getMaxRows() - 1, 1).setNumberFormat('@');
  sh.getRange(2, COL['Pincode'], sh.getMaxRows() - 1, 1).setNumberFormat('@');
  sh.getRange(2, COL['Order date'], sh.getMaxRows() - 1, 1).setNumberFormat('dd-MMM-yyyy hh:mm');
  sh.getRange(2, COL['Paid date'], sh.getMaxRows() - 1, 2).setNumberFormat('dd-MMM-yyyy');

  // Remove old triggers from this project, then add fresh ones
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('onStatusEdit').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('dailyDigest').timeBased().everyDays(1).atHour(8)
    .inTimezone('Asia/Kolkata').create();

  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('META_PIXEL_ID')) props.setProperty('META_PIXEL_ID', '2244522749826995');
  if (props.getProperty('META_CAPI_TOKEN') === null) props.setProperty('META_CAPI_TOKEN', '');

  const def = ss.getSheetByName('Sheet1'); if (def && ss.getSheets().length > 1) ss.deleteSheet(def);
  Logger.log('Setup complete. Orders sheet: ' + ss.getUrl());
}

// ===================== WEBSITE ORDERS =====================
function doGet(e) {
  if (e && e.parameter && e.parameter.app) return serveApp_();
  return json_({ ok: true, service: 'Santhi Homeopathy liver kit orders' });
}

function doPost(e) {
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');

    // Spam trap: real visitors never fill this hidden field
    if (d.website) return json_({ ok: true, orderId: '' });

    const name = clean_(d.name, 80);
    const phone = String(d.phone || '').replace(/\D/g, '').slice(-10);
    if (!name) return json_({ ok: false, error: 'name' });
    if (!/^[6-9]\d{9}$/.test(phone)) return json_({ ok: false, error: 'phone' });

    const orderId = createOrder_(d, name, phone);
    sendOrderAlert_(orderId, d, name, phone);
    return json_({ ok: true, orderId: orderId });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: 'server' });
  }
}

/** Saves one order row and returns its Order ID. Used by the website form (doPost) and by "Add order" in the app. */
function createOrder_(d, name, phone) {
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    let orderId;
    const kitCode = kitCode_(d.kit), kit = kit_(kitCode);
    d.kit = kitCode;
    try {
      const sh = ensureAppColumns_();
      const props = PropertiesService.getScriptProperties();
      const seqKey = kitCode === 'LK' ? 'ORDER_SEQ' : 'ORDER_SEQ_' + kitCode;
      const n = Number(props.getProperty(seqKey) || 0) + 1;
      props.setProperty(seqKey, String(n));
      orderId = 'SHC-' + kitCode + '-' + ('000' + n).slice(-4);

      const row = new Array(HEADERS.length).fill('');
      row[COL['Order ID'] - 1] = orderId;
      row[COL['Order date'] - 1] = new Date();
      row[COL['Name'] - 1] = name;
      row[COL['Phone'] - 1] = phone;
      row[COL['District'] - 1] = clean_(d.district, 60);
      row[COL['Pincode'] - 1] = String(d.pincode || '').replace(/\D/g, '').slice(0, 6);
      row[COL['Address'] - 1] = clean_(d.address, 400);
      row[COL['Age'] - 1] = clean_(d.age, 3);
      row[COL['Gender'] - 1] = clean_(d.gender, 20);
      row[COL['Current medicines'] - 1] = clean_(d.medicines, 300);
      row[COL['Preferred call time'] - 1] = clean_(d.callTime, 40);
      row[COL['Status'] - 1] = 'New';
      row[COL['Amount (₹)'] - 1] = kit.price;
      row[COL['Source'] - 1] = clean_(d.utm_source, 60);
      row[COL['Campaign'] - 1] = clean_(d.utm_campaign, 120);
      row[COL['Ad'] - 1] = clean_(d.utm_content, 120);
      row[COL['fbc'] - 1] = clean_(d.fbc, 300);
      row[COL['fbp'] - 1] = clean_(d.fbp, 100);
      row[COL['Browser'] - 1] = clean_(d.userAgent, 300);
      sh.appendRow(row);
      sh.getRange(sh.getLastRow(), colMap_(sh)['Kit'] + 1).setValue(kitCode);
    } finally {
      lock.releaseLock();
    }
    return orderId;
}

function sendOrderAlert_(orderId, d, name, phone) {
  const kit = kit_(d.kit);
  const callMsg = 'வணக்கம் ' + name + ', Santhi Homeopathy Clinic-லிருந்து பேசுகிறோம். ' +
    'உங்கள் ' + kit.short + ' order (' + orderId + ') பற்றி டாக்டர் ஆலோசனைக்காக அழைக்கிறோம்.';
  const html =
    '<h2 style="color:#011862">New ' + esc_(kit.name) + ' order – ' + orderId + '</h2>' +
    '<table cellpadding="6" style="border-collapse:collapse;font-family:Arial;font-size:14px">' +
    tr_('Kit', esc_(kit.name) + ' – ₹' + kit.price) + tr_('Name', name) + tr_('Phone', '<a href="tel:+91' + phone + '">' + phone + '</a>') +
    tr_('District / Pincode', esc_(d.district) + ' – ' + esc_(d.pincode)) +
    tr_('Address', esc_(d.address)) + tr_('Age / Gender', esc_(d.age) + ' / ' + esc_(d.gender)) +
    tr_('Current medicines', esc_(d.medicines) || '—') + tr_('Best time to call', esc_(d.callTime) || '—') +
    tr_('From ad', esc_(d.utm_campaign) || esc_(d.utm_source) || '—') +
    '</table>' +
    '<p><a href="tel:+91' + phone + '">📞 Call now</a> &nbsp;|&nbsp; ' +
    '<a href="' + waLink_(phone, callMsg) + '">💬 WhatsApp</a></p>' +
    '<p>After the consultation, if the kit is suitable: ' +
    '<a href="' + waLink_(phone, paymentMsg_(name, orderId, d.kit)) + '">send UPI payment details on WhatsApp</a>.</p>' +
    '<p style="color:#666">Open the Orders sheet and change Status as you go: Called → Payment pending → Paid → Dispatched → Delivered.</p>';
  MailApp.sendEmail({
    to: CONFIG.ALERT_EMAIL,
    subject: '🟢 New ' + kit.short + ' order ' + orderId + ' – ' + name + ' (' + (d.district || '') + ')',
    htmlBody: html,
    name: 'Santhi Orders'
  });
}

function paymentMsg_(name, orderId, kitCode) {
  const kit = kit_(kitCode || orderKit_('', orderId));
  return 'வணக்கம் ' + name + ', டாக்டர் ஆலோசனைக்கு நன்றி. ' +
    kit.short + ' (' + orderId + ') – ₹' + kit.price + '\n' +
    'UPI ID: ' + CONFIG.UPI_ID + ' (Santhi Homeopathy)\n' +
    'QR code / UPI app-ல் பணம் செலுத்த: https://santhihomeopathy.github.io/santhi-clinic/pay.html?o=' + encodeURIComponent(orderId) + '&a=' + kit.price + '&k=' + encodeURIComponent(kit.short) + '\n' +
    'பணம் செலுத்திய பின் screenshot-ஐ இங்கே அனுப்புங்கள். 1–2 நாட்களில் dispatch செய்யப்படும்.\n' +
    'நாங்கள் ஒருபோதும் உங்கள் UPI PIN / OTP கேட்க மாட்டோம்.';
}

// ===================== STATUS CHANGES =====================
function onStatusEdit(e) {
  try {
    const sh = e.range.getSheet();
    if (sh.getName() !== CONFIG.SHEET_NAME || e.range.getColumn() !== COL['Status'] || e.range.getRow() < 2) return;
    const row = e.range.getRow();
    const status = String(e.value || '');

    if (status === 'Paid') {
      if (!sh.getRange(row, COL['Paid date']).getValue()) sh.getRange(row, COL['Paid date']).setValue(new Date());
      if (!sh.getRange(row, COL['Meta sale sent']).getValue()) {
        const result = sendMetaPurchase_(sh, row);
        sh.getRange(row, COL['Meta sale sent']).setValue(result);
      }
    }
    if (status === 'Dispatched' && !sh.getRange(row, COL['Dispatch date']).getValue()) {
      sh.getRange(row, COL['Dispatch date']).setValue(new Date());
    }
  } catch (err) {
    console.error(err);
  }
}

/** Sends a "Purchase" event to Meta. Only order ID, amount, hashed phone and browser cookies – no health details. */
function sendMetaPurchase_(sh, row) {
  const props = PropertiesService.getScriptProperties();
  const pixelId = props.getProperty('META_PIXEL_ID');
  const token = props.getProperty('META_CAPI_TOKEN');
  if (!pixelId || !token) return 'skipped (pixel not set up)';

  const v = sh.getRange(row, 1, 1, HEADERS.length).getValues()[0];
  const phone = String(v[COL['Phone'] - 1]).replace(/\D/g, '');
  const userData = {
    ph: [sha256_('91' + phone.slice(-10))],
    country: [sha256_('in')]
  };
  const fbc = v[COL['fbc'] - 1], fbp = v[COL['fbp'] - 1], ua = v[COL['Browser'] - 1];
  if (fbc) userData.fbc = String(fbc);
  if (fbp) userData.fbp = String(fbp);
  if (ua) userData.client_user_agent = String(ua);

  const orderId = String(v[COL['Order ID'] - 1]);
  const kit = kit_(orderKit_('', orderId));
  const ch = CHANNELS[String(v[COL['Source'] - 1])];   // order added by hand from a chat / call?
  const ev = {
    event_name: 'Purchase',
    event_time: Math.floor(Date.now() / 1000),
    event_id: orderId + '-purchase',
    action_source: ch ? ch.action : 'website',
    user_data: userData,
    custom_data: { currency: CONFIG.CURRENCY, value: Number(v[COL['Amount (₹)'] - 1]) || kit.price, order_id: orderId, content_name: kit.name }
  };
  if (!ch) ev.event_source_url = 'https://santhihomeopathy.github.io/santhi-clinic/' + kit.page;
  return metaSend_(pixelId, token, ev);
}

/** Lead for an order added by hand in the app (someone who messaged or called directly). Matched by hashed phone. */
function sendMetaLead_(orderId, phone, channel, kitCode) {
  const props = PropertiesService.getScriptProperties();
  const pixelId = props.getProperty('META_PIXEL_ID');
  const token = props.getProperty('META_CAPI_TOKEN');
  if (!pixelId || !token) return 'skipped (pixel not set up)';
  const ch = CHANNELS[channel] || CHANNELS.other, kit = kit_(kitCode);
  return metaSend_(pixelId, token, {
    event_name: 'Lead',
    event_time: Math.floor(Date.now() / 1000),
    event_id: orderId,
    action_source: ch.action,
    user_data: { ph: [sha256_('91' + String(phone).replace(/\D/g, '').slice(-10))], country: [sha256_('in')] },
    custom_data: { currency: CONFIG.CURRENCY, value: kit.price, content_name: kit.name, lead_source: ch.label }
  });
}

function metaSend_(pixelId, token, ev) {
  const url = 'https://graph.facebook.com/' + CONFIG.GRAPH_API_VERSION + '/' + pixelId + '/events?access_token=' + encodeURIComponent(token);
  const res = UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json', payload: JSON.stringify({ data: [ev] }), muteHttpExceptions: true });
  const code = res.getResponseCode();
  return code === 200 ? 'sent ' + Utilities.formatDate(new Date(), 'Asia/Kolkata', 'dd-MMM HH:mm') : 'error ' + code + ': ' + res.getContentText().slice(0, 150);
}

/** Select a row and run this from the editor to resend a failed Meta sale. */
function resendMetaSaleForActiveRow() {
  const sh = sheet_();
  const row = sh.getActiveRange().getRow();
  sh.getRange(row, COL['Meta sale sent']).setValue(sendMetaPurchase_(sh, row));
}

// ===================== DAILY EMAIL =====================
function dailyDigest() {
  const sh = sheet_();
  const last = sh.getLastRow();
  if (last < 2) return;
  const rows = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
  const today = startOfDay_(new Date());

  const lists = { call: [], pay: [], fu: [] };
  rows.forEach(function (r) {
    const status = r[COL['Status'] - 1];
    const item = { kit: kit_(orderKit_('', r[0])).short, id: r[0], name: r[COL['Name'] - 1], phone: String(r[COL['Phone'] - 1]), district: r[COL['District'] - 1], time: r[COL['Preferred call time'] - 1] };
    if (status === 'New' || status === 'Called') lists.call.push(item);
    if (status === 'Payment pending') lists.pay.push(item);
    const disp = r[COL['Dispatch date'] - 1];
    if (disp instanceof Date && (status === 'Dispatched' || status === 'Delivered')) {
      const days = Math.round((today - startOfDay_(disp)) / 86400000);
      followupsFor_(orderKit_('', r[0])).forEach(function (f) { if (days === f.day) lists.fu.push(Object.assign({}, item, { time: '', label: f.label })); });
    }
  });

  const total = Object.keys(lists).reduce(function (s, k) { return s + lists[k].length; }, 0);
  if (!total) return;

  const section = function (title, arr) {
    if (!arr.length) return '';
    return '<h3 style="color:#011862">' + title + ' (' + arr.length + ')</h3><ul>' + arr.map(function (i) {
      return '<li><b>' + esc_(i.name) + '</b> – ' + esc_(i.kit) + ' ' + esc_(i.id) + ' – ' + esc_(i.district) + (i.time ? ' – call: ' + esc_(i.time) : '') + (i.label ? ' – <b>' + esc_(i.label) + '</b>' : '') +
        ' – <a href="tel:+91' + i.phone + '">' + i.phone + '</a> · <a href="' + waLink_(i.phone, '') + '">WhatsApp</a></li>';
    }).join('') + '</ul>';
  };
  const html = '<div style="font-family:Arial;font-size:14px">' +
    section('📞 Consultation calls to make', lists.call) +
    section('💰 Waiting for UPI payment', lists.pay) +
    section('🩺 Follow-ups due today', lists.fu) +
    '<p><a href="https://script.google.com/macros/s/AKfycbz_Sm2MaiJTQJhk0bO4QWY1lhISvvUsESmg5WbNu3KTdywPZ_V6pD_uVhCsZUZai6i8Gw/exec?app=1">Open the Santhi Orders app</a></p>' +
    '</div>';
  MailApp.sendEmail({ to: CONFIG.ALERT_EMAIL, subject: '☀️ Santhi Orders – today\'s list (' + total + ')', htmlBody: html, name: 'Santhi Orders' });
}

// ===================== HELPERS =====================
/** The orders spreadsheet. Created automatically the first time (works for a standalone or sheet-bound script). */
function ss_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  let ss = null;
  try { ss = SpreadsheetApp.getActive(); } catch (e) {}
  if (!ss) ss = SpreadsheetApp.create('Liver Kit Orders – Santhi Homeopathy');
  props.setProperty('SHEET_ID', ss.getId());
  return ss;
}

/** Run this to get the link to your Orders sheet (shown in the Execution log). */
function showSheetLink() { Logger.log(ss_().getUrl()); }

function sheet_() {
  const sh = ss_().getSheetByName(CONFIG.SHEET_NAME);
  if (!sh) throw new Error('Run setup() first');
  return sh;
}
function json_(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }
function clean_(s, max) {
  // Strip leading = + - @ so a form entry can never become a spreadsheet formula
  return String(s == null ? '' : s).replace(/[\u0000-\u001f]/g, ' ').replace(/^[=+\-@]+/, '').trim().slice(0, max || 200);
}
function esc_(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
function tr_(k, v) { return '<tr><td style="border:1px solid #ddd;background:#f3faf1"><b>' + k + '</b></td><td style="border:1px solid #ddd">' + v + '</td></tr>'; }
function waLink_(phone, text) { return 'https://wa.me/91' + String(phone).slice(-10) + (text ? '?text=' + encodeURIComponent(text) : ''); }
function sha256_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s).trim().toLowerCase(), Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}
function startOfDay_(d) { const x = new Date(d); x.setHours(0, 0, 0, 0); return x; }
