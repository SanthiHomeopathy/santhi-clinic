/**
 * Santhi Orders – private phone app (only santhihomoeocare@gmail.com can open it).
 * Open:  <web app URL>?app=1
 */
const APP_EXTRA_HEADERS = ['Delivered date', 'Follow-ups done', 'WhatsApp STOP', 'Patient ID', 'Last contact', 'Kit', 'Last offer', 'Meta lead sent'];
const PATIENT_HEADERS = ['Patient ID', 'Added date', 'Name', 'Phone', 'Age', 'Gender', 'District', 'Address', 'Source order', 'Current medicines', 'Notes'];

// Follow-up plan: days after dispatch
const FOLLOWUPS = [
  { code: 'DEL', day: 4,  label: 'Delivery check' },
  { code: 'W1',  day: 7,  label: 'Week 1 check-in' },
  { code: 'W2',  day: 14, label: 'Week 2 check-in' },
  { code: 'W3',  day: 21, label: 'Week 3 check-in' },
  { code: 'REF', day: 25, label: 'Refill reminder' },
  { code: 'W4',  day: 30, label: '1-month review' },
  { code: 'W6',  day: 42, label: 'Week 6 check-in' },
  { code: 'W8',  day: 56, label: 'Week 8 check-in' },
  { code: 'REV', day: 60, label: '2-month review + clinic invite' }
];

/** Follow-up plan for a kit (its own list if set in KITS, else the standard plan). */
function followupsFor_(code) { const k = kit_(code); return (k && k.followups) || FOLLOWUPS; }

function serveApp_() {
  if (!isOwner_()) {
    return HtmlService.createHtmlOutput('<p style="font-family:sans-serif;padding:24px">Private page. Sign in with the clinic Google account.</p>');
  }
  return HtmlService.createHtmlOutputFromFile('App')
    .setTitle('Santhi Orders')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setFaviconUrl('https://santhihomeopathy.github.io/santhi-clinic/favicon.png');
}

function isOwner_() {
  try { return Session.getActiveUser().getEmail().toLowerCase() === CONFIG.ALERT_EMAIL; } catch (e) { return false; }
}
function guard_() { if (!isOwner_()) throw new Error('Not allowed'); }

/** Adds the extra columns and the Patients tab if missing. Safe to run many times. */
function ensureAppColumns_() {
  const sh = sheet_();
  const lastCol = sh.getLastColumn();
  const head = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
  APP_EXTRA_HEADERS.forEach(function (h) {
    if (head.indexOf(h) === -1) {
      const c = sh.getLastColumn() + 1;
      sh.getRange(1, c).setValue(h).setFontWeight('bold').setBackground('#0e4a30').setFontColor('#ffffff');
      head.push(h);
    }
  });
  const ss = ss_();
  let p = ss.getSheetByName('Patients');
  if (!p) {
    p = ss.insertSheet('Patients');
    p.getRange(1, 1, 1, PATIENT_HEADERS.length).setValues([PATIENT_HEADERS])
      .setFontWeight('bold').setBackground('#0e4a30').setFontColor('#ffffff');
    p.setFrozenRows(1);
    p.getRange('D:D').setNumberFormat('@');
  }
  return sh;
}

function colMap_(sh) {
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const m = {}; head.forEach(function (h, i) { m[String(h)] = i; }); return m;
}

function fmtDate_(d) { return d instanceof Date ? Utilities.formatDate(d, 'Asia/Kolkata', 'dd MMM yyyy') : ''; }

function parseDone_(s) {
  const o = {}; String(s || '').split(',').forEach(function (x) { x = x.trim(); if (x) o[x.split(':')[0]] = x; }); return o;
}

/** All data the app needs. */
function appData() {
  guard_();
  const sh = ensureAppColumns_();
  const c = colMap_(sh);
  const last = sh.getLastRow();
  const today = startOfDay_(new Date());
  const orders = [];
  if (last >= 2) {
    sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues().forEach(function (r, i) {
      if (!r[c['Order ID']]) return;
      const status = String(r[c['Status']] || '');
      const disp = r[c['Dispatch date']];
      const done = parseDone_(r[c['Follow-ups done']]);
      const stop = String(r[c['WhatsApp STOP']] || '') !== '';
      const kc = orderKit_(r[c['Kit']], r[c['Order ID']]), plan = followupsFor_(kc);
      const due = [];
      if (disp instanceof Date && (status === 'Dispatched' || status === 'Delivered') && !stop) {
        const days = Math.round((today - startOfDay_(disp)) / 86400000);
        plan.forEach(function (f) { if (days >= f.day && !done[f.code]) due.push({ code: f.code, label: f.label, day: f.day, late: days - f.day }); });
      }
      const fuDone = plan.filter(function (f) { return done[f.code]; }).length;
      orders.push({
        row: i + 2, id: String(r[c['Order ID']]), date: fmtDate_(r[c['Order date']]),
        name: String(r[c['Name']]), phone: String(r[c['Phone']]), district: String(r[c['District']]),
        pincode: String(r[c['Pincode']]), address: String(r[c['Address']]), age: String(r[c['Age']]),
        gender: String(r[c['Gender']]), meds: String(r[c['Current medicines']]), callTime: String(r[c['Preferred call time']]),
        status: status, paid: fmtDate_(r[c['Paid date']]), dispatched: fmtDate_(disp),
        tracking: String(r[c['Courier / tracking']] || ''), notes: String(r[c['Notes']] || ''),
        stop: stop, patientId: String(r[c['Patient ID']] || ''), due: due, fuDone: fuDone, fuTotal: plan.length, kit: kc, amount: Number(r[c['Amount (₹)']]) || kit_(kc).price,
        lastContact: fmtDate_(r[c['Last contact']]), source: String(r[c['Source']] || ''), metaLead: String(r[c['Meta lead sent']] || ''),
        lastOffer: fmtDate_(r[c['Last offer']]), lastOfferMs: r[c['Last offer']] instanceof Date ? r[c['Last offer']].getTime() : 0
      });
    });
  }
  const patients = [];
  const p = ss_().getSheetByName('Patients');
  if (p && p.getLastRow() >= 2) {
    p.getRange(2, 1, p.getLastRow() - 1, PATIENT_HEADERS.length).getValues().forEach(function (r) {
      if (r[0]) patients.push({ id: String(r[0]), added: fmtDate_(r[1]), name: String(r[2]), phone: String(r[3]), age: String(r[4]), gender: String(r[5]), district: String(r[6]), order: String(r[8]), notes: String(r[10]) });
    });
  }
  return { orders: orders.reverse(), patients: patients.reverse(), statuses: STATUSES, followups: FOLLOWUPS,
    upi: CONFIG.UPI_ID, kits: KITS, channels: CHANNELS, today: fmtDate_(new Date()), now: Date.now(), sheetUrl: ss_().getUrl() };
}

function findRow_(sh, c, id) {
  const ids = sh.getRange(2, c['Order ID'] + 1, Math.max(sh.getLastRow() - 1, 1), 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  throw new Error('Order not found: ' + id);
}

function touch_(sh, c, row) { sh.getRange(row, c['Last contact'] + 1).setValue(new Date()); }

/** Change status – does the same work the sheet edit trigger does (paid date + Meta sale, dispatch date). */
function appSetStatus(id, status) {
  guard_();
  if (STATUSES.indexOf(status) === -1) throw new Error('Bad status');
  const sh = ensureAppColumns_(); const c = colMap_(sh); const row = findRow_(sh, c, id);
  sh.getRange(row, c['Status'] + 1).setValue(status);
  if (status === 'Paid') {
    if (!sh.getRange(row, c['Paid date'] + 1).getValue()) sh.getRange(row, c['Paid date'] + 1).setValue(new Date());
    if (!sh.getRange(row, c['Meta sale sent'] + 1).getValue()) sh.getRange(row, c['Meta sale sent'] + 1).setValue(sendMetaPurchase_(sh, row));
  }
  if (status === 'Dispatched' && !sh.getRange(row, c['Dispatch date'] + 1).getValue()) sh.getRange(row, c['Dispatch date'] + 1).setValue(new Date());
  if (status === 'Delivered' && !sh.getRange(row, c['Delivered date'] + 1).getValue()) sh.getRange(row, c['Delivered date'] + 1).setValue(new Date());
  return appData();
}

function appDispatch(id, courier, tracking) {
  guard_();
  const sh = ensureAppColumns_(); const c = colMap_(sh); const row = findRow_(sh, c, id);
  const t = clean_(courier, 40) + (tracking ? ' – ' + clean_(tracking, 60) : '');
  sh.getRange(row, c['Courier / tracking'] + 1).setValue(t);
  sh.getRange(row, c['Status'] + 1).setValue('Dispatched');
  if (!sh.getRange(row, c['Dispatch date'] + 1).getValue()) sh.getRange(row, c['Dispatch date'] + 1).setValue(new Date());
  touch_(sh, c, row);
  return appData();
}

function appFollowup(id, code, skipped) {
  guard_();
  const sh = ensureAppColumns_(); const c = colMap_(sh); const row = findRow_(sh, c, id);
  const cell = sh.getRange(row, c['Follow-ups done'] + 1);
  const done = parseDone_(cell.getValue());
  done[code] = code + ':' + Utilities.formatDate(new Date(), 'Asia/Kolkata', 'dd-MMM') + (skipped ? ' skipped' : '');
  cell.setValue(Object.keys(done).map(function (k) { return done[k]; }).join(', '));
  touch_(sh, c, row);
  return appData();
}

function appContacted(id) {
  guard_();
  const sh = ensureAppColumns_(); const c = colMap_(sh); touch_(sh, c, findRow_(sh, c, id));
  return true;
}

function appStop(id, stop) {
  guard_();
  const sh = ensureAppColumns_(); const c = colMap_(sh); const row = findRow_(sh, c, id);
  sh.getRange(row, c['WhatsApp STOP'] + 1).setValue(stop ? 'STOP ' + Utilities.formatDate(new Date(), 'Asia/Kolkata', 'dd-MMM-yyyy') : '');
  return appData();
}

/** Records that an offer message was sent (date in 'Last offer' and 'Last contact'). */
function appOfferSent(id) {
  guard_();
  const sh = ensureAppColumns_(); const c = colMap_(sh); const row = findRow_(sh, c, id);
  sh.getRange(row, c['Last offer'] + 1).setValue(new Date());
  touch_(sh, c, row);
  return true;
}

/** "Add order" in the app: someone who messaged or called directly. Optionally sends a Lead to Meta. */
function appAddOrder(d) {
  guard_();
  d = d || {};
  const name = clean_(d.name, 80);
  const phone = String(d.phone || '').replace(/\D/g, '').slice(-10);
  if (!name) throw new Error('Name is required');
  if (!/^[6-9]\d{9}$/.test(phone)) throw new Error('Enter a 10-digit mobile number');
  const channel = CHANNELS[d.channel] ? d.channel : 'other';
  d.utm_source = channel;
  d.utm_campaign = d.fromAd === 'yes' ? 'Saw our ad' : (d.fromAd === 'no' ? 'Not from ad' : 'Not sure');
  d.utm_content = 'Added in app';
  d.fbc = ''; d.fbp = ''; d.userAgent = '';
  const orderId = createOrder_(d, name, phone);
  const sh = ensureAppColumns_(); const c = colMap_(sh); const row = findRow_(sh, c, orderId);
  if (d.note) sh.getRange(row, c['Notes'] + 1).setValue(Utilities.formatDate(new Date(), 'Asia/Kolkata', 'dd-MMM') + ': ' + clean_(d.note, 300));
  let lead = 'not sent';
  if (d.metaLead) lead = sendMetaLead_(orderId, phone, channel, d.kit);
  sh.getRange(row, c['Meta lead sent'] + 1).setValue(lead);
  touch_(sh, c, row);
  return { orderId: orderId, lead: lead, data: appData() };
}

/** "Edit details" in the app: fix name, phone, address and the other form fields. */
function appEditOrder(id, d) {
  guard_();
  d = d || {};
  const sh = ensureAppColumns_(); const c = colMap_(sh); const row = findRow_(sh, c, id);
  const phone = String(d.phone || '').replace(/\D/g, '').slice(-10);
  if (!clean_(d.name, 80)) throw new Error('Name is required');
  if (!/^[6-9]\d{9}$/.test(phone)) throw new Error('Enter a 10-digit mobile number');
  const set = { 'Name': clean_(d.name, 80), 'Phone': phone, 'District': clean_(d.district, 60),
    'Pincode': String(d.pincode || '').replace(/\D/g, '').slice(0, 6), 'Address': clean_(d.address, 400),
    'Age': clean_(d.age, 3), 'Gender': clean_(d.gender, 20), 'Current medicines': clean_(d.medicines, 300),
    'Preferred call time': clean_(d.callTime, 40) };
  Object.keys(set).forEach(function (k) { sh.getRange(row, c[k] + 1).setValue(set[k]); });
  return appData();
}

function appNote(id, text) {
  guard_();
  const sh = ensureAppColumns_(); const c = colMap_(sh); const row = findRow_(sh, c, id);
  const old = String(sh.getRange(row, c['Notes'] + 1).getValue() || '');
  const add = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'dd-MMM') + ': ' + clean_(text, 300);
  sh.getRange(row, c['Notes'] + 1).setValue(old ? old + '\n' + add : add);
  return appData();
}

function appToPatient(id) {
  guard_();
  const sh = ensureAppColumns_(); const c = colMap_(sh); const row = findRow_(sh, c, id);
  const v = sh.getRange(row, 1, 1, sh.getLastColumn()).getValues()[0];
  if (v[c['Patient ID']]) return appData();
  const p = ss_().getSheetByName('Patients');
  const props = PropertiesService.getScriptProperties();
  const n = Number(props.getProperty('PATIENT_SEQ') || 0) + 1;
  props.setProperty('PATIENT_SEQ', String(n));
  const pid = 'SHC-P-' + ('000' + n).slice(-4);
  p.appendRow([pid, new Date(), v[c['Name']], String(v[c['Phone']]), v[c['Age']], v[c['Gender']], v[c['District']], v[c['Address']], v[c['Order ID']], v[c['Current medicines']], '']);
  sh.getRange(row, c['Patient ID'] + 1).setValue(pid);
  return appData();
}
