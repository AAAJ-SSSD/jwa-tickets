/******************************************************************
 *  JWA Gathering Night — Online Tickets  (back end only)
 *  Google Apps Script web app, bound to the Google Sheet.
 *
 *  All pages (booking form, tickets, payment result, staff scanner)
 *  live on the website (GitHub Pages, folder /docs). This script only:
 *    - saves bookings and tickets in the Sheet
 *    - talks to HALA (payments) and receives its webhook
 *    - emails the tickets
 *    - checks tickets for the staff scanner (staff PIN)
 *  The website talks to it with POST requests: { api: '...', ... }.
 ******************************************************************/

// ====== 1) SETTINGS — edit these ======
const CONFIG = {
  EVENT_NAME:    'JWA Gathering Night',
  EVENT_NAME_AR: 'ليلة اللقاء — أكاديمية عالم جدة العالمية',
  ORGANIZER:     'Jeddah World Academy',
  VENUE:         'Jeddah World Academy',

  DATES: [
    { value: '2027-01-20', label: 'Wednesday, 20 January 2027', labelAr: 'الأربعاء ٢٠ يناير ٢٠٢٧' },
    { value: '2027-01-21', label: 'Thursday, 21 January 2027',  labelAr: 'الخميس ٢١ يناير ٢٠٢٧' },
  ],

  PRICE_ADULT_SAR: 40,
  PRICE_KID_SAR:   20,
  KID_AGE_LABEL:   'under 10',
  KID_AGE_LABEL_AR:'أقل من ١٠ سنوات',
  MIN_ADULTS:      1,      // every order needs at least one adult
  MAX_PER_TYPE:    10,     // max adults (and max kids) per order

  CAPACITY_PER_DATE: 300,  // max people per night (adults + kids)

  PAYMENT_MODE: 'TEST',    // 'TEST' = fake payment page for testing, 'HALA' = real payments (see Payment.gs)

  PENDING_HOLD_MINUTES: 30,  // an unpaid order holds its seats for this long

  TIMEZONE: 'Asia/Riyadh',

  // The website (GitHub Pages). Must end with a slash.
  SITE_URL: 'https://aaaj-sssd.github.io/jwa-tickets/',

  APP_URL:  '',              // optional: this script's /exec URL (for the HALA webhook). Blank = detected automatically.
};

const TABLES = {
  Orders:  ['OrderID', 'OrderKey', 'Name', 'Email', 'Phone', 'EventDate', 'Adults', 'Kids', 'TotalSAR',
            'Status', 'PaymentRef', 'CreatedAt', 'PaidAt', 'EmailSentAt', 'Notes'],
  Tickets: ['TicketID', 'AccessKey', 'OrderID', 'Type', 'Label', 'Holder', 'EventDate', 'Status', 'UsedAt', 'Notes'],
};


// ====== 2) ONE-TIME SETUP — run once from the editor ======
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(TABLES).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      const h = TABLES[name];
      sh.appendRow(h);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, h.length).setFontWeight('bold').setBackground('#e8f3ee');
      sh.hideColumns(h.indexOf(name === 'Orders' ? 'OrderKey' : 'AccessKey') + 1);
    }
  });
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('SIGNING_SECRET')) props.setProperty('SIGNING_SECRET', Utilities.getUuid() + Utilities.getUuid());
  if (!props.getProperty('STAFF_PIN')) props.setProperty('STAFF_PIN', newPin_());
  Logger.log('Setup done. Staff PIN: ' + props.getProperty('STAFF_PIN'));
}


// ====== 3) SHEET MENU ======
function onOpen() {
  SpreadsheetApp.getUi().createMenu('🎟 Tickets')
    .addItem('Resend tickets email (selected order)', 'menuResendEmail')
    .addItem('Mark selected order as PAID (manual)', 'menuMarkPaid')
    .addItem('Cancel selected order (refund)', 'menuCancelOrder')
    .addSeparator()
    .addItem('Show staff PIN', 'menuShowPin')
    .addItem('Make a new staff PIN', 'menuNewPin')
    .addToUi();
}

function menuResendEmail() {
  const o = selectedOrder_();
  if (!o) return;
  const ui = SpreadsheetApp.getUi();
  if (o.Status !== 'PAID') { ui.alert('This order is not paid yet.'); return; }
  sendOrderEmail_(o);
  ui.alert('Tickets email sent to ' + o.Email);
}

function menuMarkPaid() {
  const o = selectedOrder_();
  if (!o) return;
  const ui = SpreadsheetApp.getUi();
  if (o.Status !== 'PENDING') { ui.alert('Status is ' + o.Status + ' — nothing to do.'); return; }
  const ok = ui.alert('Mark ' + o.OrderID + ' (' + o.Name + ', SAR ' + o.TotalSAR + ') as PAID and email the tickets?\n' +
                      'Only do this after confirming the payment in the HALA dashboard.', ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  markOrderPaid_(o.OrderID, 'MANUAL', 'manual (sheet menu)');
  ui.alert('Done — tickets emailed to ' + o.Email);
}

function menuShowPin() {
  SpreadsheetApp.getUi().alert('Staff scanner PIN: ' + PropertiesService.getScriptProperties().getProperty('STAFF_PIN'));
}

// New 8-digit PIN. Every staff phone is logged out and must enter the new PIN.
function menuNewPin() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Make a new staff PIN?\nEvery scanner phone will be logged out and must enter the new PIN.', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  const pin = newPin_();
  PropertiesService.getScriptProperties().setProperty('STAFF_PIN', pin);
  ui.alert('New staff PIN: ' + pin);
}

function newPin_() { return String(Math.floor(10000000 + Math.random() * 90000000)); }

// Cancels a booking (for example after a refund): the order and its unused tickets become CANCELLED,
// their seats are freed, and the scanner refuses those tickets. Refund the money in HALA yourself.
function menuCancelOrder() {
  const o = selectedOrder_();
  if (!o) return;
  const ui = SpreadsheetApp.getUi();
  if (o.Status === 'CANCELLED') { ui.alert('This order is already cancelled.'); return; }
  const tickets = findAll_('Tickets', 'OrderID', o.OrderID);
  const used = tickets.filter(t => t.Status === 'USED').length;
  const ok = ui.alert('Cancel ' + o.OrderID + ' (' + o.Name + ', ' + o.Adults + ' adult(s) + ' + o.Kids + ' kid(s), SAR ' + o.TotalSAR + ')?\n' +
    (used ? used + ' of its tickets were already used and stay as USED. ' : '') +
    'The other tickets will stop working and their seats become free again.\n' +
    'Refund the money in the HALA dashboard yourself.', ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    update_('Orders', o._row, { Status: 'CANCELLED', Notes: addNote_(o.Notes, 'Cancelled') });
    tickets.forEach(t => {
      if (t.Status !== 'USED') update_('Tickets', t._row, { Status: 'CANCELLED', Notes: addNote_(t.Notes, 'Order cancelled') });
    });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  ui.alert(o.OrderID + ' is cancelled.');
}

function selectedOrder_() {
  const sh = SpreadsheetApp.getActiveSheet();
  const row = sh.getActiveRange().getRow();
  if (sh.getName() !== 'Orders' || row < 2) {
    SpreadsheetApp.getUi().alert('Select an order row in the "Orders" sheet first.');
    return null;
  }
  return find_('Orders', 'OrderID', sh.getRange(row, 1).getValue());
}


// ====== 4) WEB APP ENTRY POINTS ======
// Opening the /exec link in a browser sends people to the website.
// Old links from earlier emails (?page=order / ?page=ticket / ?page=return) still work.
function doGet(e) {
  const p = (e && e.parameter) || {};
  const q = (k, v) => k + '=' + encodeURIComponent(v || '');
  let url = CONFIG.SITE_URL;
  if (p.page === 'order')       url += 'tickets.html?' + q('order', p.id) + '&' + q('k', p.k);
  else if (p.page === 'ticket') url += 'tickets.html?' + q('ticket', p.id) + '&' + q('k', p.k);
  else if (p.page === 'return') url += 'done.html?' + q('id', p.id) + '&' + q('k', p.k);
  else if (p.page === 'scan')   url += 'scan/';
  return HtmlService.createHtmlOutput(
    '<base target="_top"><script>window.top.location.replace(' + JSON.stringify(url) + ');</script>' +
    '<p style="font-family:sans-serif">Opening <a href="' + esc_(url) + '">' + esc_(url) + '</a>…</p>')
    .setTitle(CONFIG.EVENT_NAME);
}

// Two kinds of POST arrive here:
//  - from the website: JSON with an "api" field (text/plain, so the browser sends no preflight)
//  - the HALA payment webhook. Its body is not trusted: we take the order ID from it,
//    then ask HALA for the real status.
function doPost(e) {
  let body = {};
  try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) {}
  if (body && body.api) return json_(api_(body));
  try {
    const o = find_('Orders', 'OrderID', halaOrderIdFromWebhook_(body));
    if (o && o.Status === 'PENDING' && halaGetStatus_(payObj_(o)) === 'PAID') markOrderPaid_(o.OrderID, o.PaymentRef, 'webhook');
  } catch (err) {
    console.error('doPost error', err);
  }
  return ContentService.createTextOutput('OK');
}

function api_(b) {
  try {
    switch (b.api) {
      // ---- guests (website)
      case 'info':        return { ok: true, cfg: publicConfig_(), availability: getAvailability_() };
      case 'register':    return Object.assign({ ok: true }, register_(b.form));
      case 'order':       return orderStatus_(b.id, b.k);
      case 'tickets':     return ticketsApi_(b.mode, b.id, b.k);
      case 'mockPay':     return Object.assign({ ok: true }, mockPay_(b.id, b.k));
      // ---- staff scanner. Login needs the PIN and returns a session key for the day;
      //      every other staff call needs that key (see checkStaff_).
      case 'login':       checkPin_(b.pin); return { ok: true, session: newSession_(), stats: stats_() };
      case 'stats':       checkStaff_(b); return { ok: true, stats: stats_() };
      case 'lookup':      checkStaff_(b); return lookupTicket_(b.id);
      case 'preview': {   // scan → preview (nothing saved) → staff taps Admit
        checkStaff_(b);
        const p = parseToken_(b.t);
        return p.ok ? previewTicket_(p.id) : { ok: false, reason: p.reason };
      }
      case 'admit':       checkStaff_(b); return Object.assign(doCheckIn_(String(b.id || '').trim().toUpperCase(), 'scanner Admit button'), { stats: stats_() });
      default:            return { error: 'Unknown request.' };
    }
  } catch (err) {
    return { error: String(err.message || err) };
  }
}


// ====== 5) GUEST: REGISTER ======
function getAvailability_() {
  return CONFIG.DATES.map(d => ({ value: d.value, left: Math.max(0, seatsLeft_(d.value)) }));
}

function register_(form) {
  form = form || {};
  const name   = String(form.name  || '').trim().replace(/\s+/g, ' ').slice(0, 100);
  const email  = String(form.email || '').trim().toLowerCase().slice(0, 150);
  const phone  = normalizeSaudiMobile_(form.phone);
  const date   = String(form.date  || '');
  const adults = parseInt(form.adults, 10) || 0;
  const kids   = parseInt(form.kids, 10) || 0;

  if (name.length < 3)                                   throw new Error('Please enter your full name.');
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email))      throw new Error('Please enter a valid email address.');
  if (!phone) throw new Error('Please enter a valid Saudi mobile number, e.g. 05XXXXXXXX · أدخل رقم جوال سعودي صحيح');
  if (!CONFIG.DATES.some(d => d.value === date))         throw new Error('Please choose a date.');
  if (adults < CONFIG.MIN_ADULTS)                        throw new Error('Each booking needs at least ' + CONFIG.MIN_ADULTS + ' adult.');
  if (adults > CONFIG.MAX_PER_TYPE || kids < 0 || kids > CONFIG.MAX_PER_TYPE)
                                                         throw new Error('Maximum ' + CONFIG.MAX_PER_TYPE + ' adults and ' + CONFIG.MAX_PER_TYPE + ' kids per booking.');

  const total = adults * CONFIG.PRICE_ADULT_SAR + kids * CONFIG.PRICE_KID_SAR;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let order;
  try {
    delete ROWS_.Orders;                 // read fresh inside the lock
    const left = seatsLeft_(date);
    if (left < adults + kids) throw new Error(left <= 0 ? 'Sorry, this date is sold out.' : 'Sorry, only ' + left + ' places are left on this date.');

    order = { OrderID: newId_('ORD-', 6), OrderKey: newKey_(), Name: name, Email: email, Phone: phone,
              EventDate: date, Adults: adults, Kids: kids, TotalSAR: total };
    sh_('Orders').appendRow([order.OrderID, order.OrderKey, safeCell_(name), safeCell_(email), "'" + phone, "'" + date,
                             adults, kids, total, 'PENDING', '', new Date(), '', '', '']);

    const rows = [];
    for (let i = 1; i <= adults; i++) rows.push(ticketRow_(order, 'Adult', 'Adult ' + i));
    for (let i = 1; i <= kids; i++)   rows.push(ticketRow_(order, 'Kid', 'Kid ' + i));
    const ts = sh_('Tickets');
    ts.getRange(ts.getLastRow() + 1, 1, rows.length, TABLES.Tickets.length).setValues(rows);
    SpreadsheetApp.flush();
    delete ROWS_.Orders; delete ROWS_.Tickets;
  } finally {
    lock.releaseLock();
  }

  const checkout = createCheckout_(payObj_(order));     // Payment.gs
  if (checkout.ref) updateWhere_('Orders', 'OrderID', order.OrderID, { PaymentRef: checkout.ref });
  return { orderId: order.OrderID, payUrl: checkout.url, total, adults, kids };
}

function ticketRow_(order, type, label) {
  return [newId_('JWA-', 8), newKey_(), order.OrderID, type, label, safeCell_(order.Name), "'" + order.EventDate,
          'PENDING', '', ''];
}

function payObj_(o) {
  return {
    id: o.OrderID, key: o.OrderKey, amount: Number(o.TotalSAR), ref: o.PaymentRef || '',
    name: o.Name, email: o.Email, phone: o.Phone, date: o.EventDate,
    description: CONFIG.EVENT_NAME + ' — ' + dateLabel_(o.EventDate) + ' — ' + o.Adults + ' adult(s), ' + o.Kids + ' kid(s)',
  };
}


// ====== 6) PAYMENT RESULT ======
// Used by the website's payment-result page (done.html) and test payment page (testpay.html).
// While the order is still PENDING it asks HALA for the real status.
function orderStatus_(id, k) {
  let o = find_('Orders', 'OrderID', id);
  if (!o || o.OrderKey !== String(k)) return { ok: false, reason: 'NOT_FOUND' };
  let status = o.Status;
  if (o.Status === 'PENDING' && CONFIG.PAYMENT_MODE === 'HALA') {
    const st = halaGetStatus_(payObj_(o));
    if (st === 'PAID') { o = markOrderPaid_(o.OrderID, o.PaymentRef, 'return page'); status = o.Status; }
    else if (st === 'FAILED') status = 'FAILED';
  }
  return {
    ok: true, orderId: o.OrderID, name: o.Name, email: o.Email, dateLabel: dateLabel_(o.EventDate),
    adults: o.Adults, kids: o.Kids, total: o.TotalSAR, status,
    testMode: CONFIG.PAYMENT_MODE === 'TEST',
  };
}

// TEST mode only: the website's fake payment page calls this.
function mockPay_(id, k) {
  if (CONFIG.PAYMENT_MODE !== 'TEST') throw new Error('Test payments are turned off.');
  const o = find_('Orders', 'OrderID', id);
  if (!o || o.OrderKey !== String(k)) throw new Error('Booking not found.');
  markOrderPaid_(o.OrderID, 'TEST-' + Date.now(), 'TEST payment');
  return { ordersUrl: orderUrl_(o), email: o.Email };
}

function markOrderPaid_(orderId, ref, via) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let o, changed = false;
  try {
    delete ROWS_.Orders; delete ROWS_.Tickets;   // read fresh inside the lock
    o = find_('Orders', 'OrderID', orderId);
    if (!o) return null;
    if (o.Status === 'PENDING') {
      const patch = { Status: 'PAID', PaidAt: new Date(), Notes: addNote_(o.Notes, 'Paid via ' + via) };
      if (ref) patch.PaymentRef = ref;
      update_('Orders', o._row, patch);
      findAll_('Tickets', 'OrderID', orderId).forEach(t => {
        if (t.Status === 'PENDING') update_('Tickets', t._row, { Status: 'PAID' });
      });
      SpreadsheetApp.flush();
      Object.assign(o, patch);
      changed = true;
    }
  } finally {
    lock.releaseLock();
  }
  if (changed) sendOrderEmail_(o);   // only the call that changed the status sends the email
  return o;
}


// ====== 7) EMAIL ======
function sendOrderEmail_(o) {
  const tickets = findAll_('Tickets', 'OrderID', o.OrderID);
  const images = {
    logoEvent:  Utilities.newBlob(Utilities.base64Decode(LOGO_EVENT_JPG_BASE64), 'image/jpeg', 'the-gathering.jpg'),
    logoSchool: Utilities.newBlob(Utilities.base64Decode(LOGO_SCHOOL_PNG_BASE64), 'image/png', 'jwa.png'),
  };
  const cards = tickets.map((t, n) => {
    const cid = 'qr' + n;
    images[cid] = qrBlob_(qrText_(t.TicketID), t.TicketID);
    const tag = t.Type === 'Kid' ? 'KID · ' + CONFIG.KID_AGE_LABEL : 'ADULT';
    return '<div style="border:1px solid #e3e6ee;border-radius:14px;padding:14px;margin:0 0 14px;text-align:center">' +
      '<div style="font-size:18px;font-weight:bold">' + esc_(t.Label) + '</div>' +
      '<div style="display:inline-block;font-size:12px;font-weight:bold;border-radius:20px;padding:3px 10px;margin-top:4px;' +
        (t.Type === 'Kid' ? 'background:#fff1dc;color:#a85f00' : 'background:#e7eefc;color:#1f4fb5') + '">' + esc_(tag) + '</div>' +
      '<div style="margin:10px 0 4px"><img src="cid:' + cid + '" width="240" height="240" alt="QR code ' + esc_(t.TicketID) + '"></div>' +
      '<div style="font-size:12px;color:#5c6477">' + esc_(t.TicketID) + ' · <a href="' + ticketUrl_(t) + '" style="color:#9b2a1c">open / forward</a></div>' +
    '</div>';
  }).join('');

  const html =
    '<div style="font-family:Arial,sans-serif;max-width:540px;margin:auto;color:#2b1a14">' +
      '<table style="width:100%;border-collapse:collapse;margin-bottom:6px"><tr>' +
        '<td style="width:64px"><img src="cid:logoSchool" width="64" alt="Jeddah World Academy"></td>' +
        '<td style="font-size:12px;color:#5c6477;padding-left:8px">Jeddah World Academy<br>أكاديمية عالم جدة العالمية</td>' +
      '</tr></table>' +
      '<div style="text-align:center;margin:4px 0 10px"><img src="cid:logoEvent" width="260" alt="The Gathering — J.W.A"></div>' +
      '<div dir="rtl" style="color:#5c6477;margin-bottom:16px;text-align:center">' + esc_(CONFIG.EVENT_NAME_AR) + '</div>' +
      '<p>Dear ' + esc_(o.Name) + ',</p>' +
      '<p>Your payment was received and your tickets are confirmed.</p>' +
      '<table style="border-collapse:collapse;margin:10px 0">' +
        row_('Booking', o.OrderID) + row_('Date', dateLabel_(o.EventDate)) + row_('Venue', CONFIG.VENUE) +
        row_('Tickets', o.Adults + ' adult(s) + ' + o.Kids + ' kid(s)') + row_('Paid', 'SAR ' + o.TotalSAR) +
      '</table>' +
      '<p style="font-size:14px;color:#2b1a14;background:#fdf1e4;border-radius:10px;padding:10px 12px">' +
        '<b>At the entrance, show one QR code per person.</b> You can show this email, a screenshot, or a printout. ' +
        'Each QR code works <b>once only</b>, so do not share it with anyone outside your group.</p>' +
      '<p dir="rtl" style="font-size:14px;color:#2b1a14;background:#fdf1e4;border-radius:10px;padding:10px 12px">' +
        '<b>عند الدخول اعرض رمز QR لكل شخص.</b> يمكنك عرض هذا البريد أو صورة الشاشة أو نسخة مطبوعة. ' +
        'كل رمز يُستخدم <b>مرة واحدة فقط</b>، فلا تشاركه مع أحد خارج مجموعتك.</p>' +
      cards +
      '<p style="margin:18px 0"><a href="' + orderUrl_(o) + '" style="background:#9b2a1c;color:#fff;padding:12px 20px;' +
        'border-radius:10px;text-decoration:none;font-weight:bold;display:inline-block">Open all tickets · افتح جميع التذاكر</a></p>' +
    '</div>';

  MailApp.sendEmail({
    to: o.Email,
    subject: 'Your tickets — ' + CONFIG.EVENT_NAME + ' (' + dateLabel_(o.EventDate) + ')',
    htmlBody: html,
    inlineImages: images,
    name: CONFIG.ORGANIZER,
  });
  updateWhere_('Orders', 'OrderID', o.OrderID, { EmailSentAt: new Date() });
}

function row_(k, v) {
  return '<tr><td style="padding:4px 14px 4px 0;color:#5c6477">' + esc_(k) + '</td><td style="padding:4px 0"><b>' + esc_(v) + '</b></td></tr>';
}


// ====== 8) GUEST: TICKETS (fixed, single-use QR) ======
// mode 'order' = all tickets of a booking, mode 'ticket' = one person's ticket
function ticketsFor_(mode, id, k) {
  if (mode === 'order') {
    const o = find_('Orders', 'OrderID', id);
    if (!o || o.OrderKey !== String(k)) return null;
    return { order: o, tickets: findAll_('Tickets', 'OrderID', o.OrderID) };
  }
  const t = find_('Tickets', 'TicketID', id);
  if (!t || t.AccessKey !== String(k)) return null;
  return { order: find_('Orders', 'OrderID', t.OrderID), tickets: [t] };
}

// The website's tickets page draws the QR codes itself from "qr" (the signed ticket code).
function ticketsApi_(mode, id, k) {
  const r = ticketsFor_(mode, id, k);
  if (!r) return { ok: false, reason: 'NOT_FOUND' };
  if (r.order.Status === 'CANCELLED') return { ok: false, reason: 'CANCELLED' };
  if (r.order.Status !== 'PAID') return { ok: false, reason: 'NOT_PAID' };
  return {
    ok: true, name: r.order.Name, dateLabel: dateLabel_(r.order.EventDate), kidAge: CONFIG.KID_AGE_LABEL,
    items: r.tickets.map(t => ({
      id: t.TicketID, label: t.Label, type: t.Type, status: t.Status, usedAt: fmt_(t.UsedAt),
      qr: t.Status === 'PAID' ? qrText_(t.TicketID) : '',
    })),
  };
}

// QR content = just the signed ticket code (short → a simple QR that scans fast, even from a
// phone screen). The code never changes; the ticket becomes useless after its first admit.
// (Old tickets that hold a full link still scan: parseToken_ reads both.)
function qrText_(ticketId) { return makeToken_(ticketId); }

function makeToken_(id) { return id + '.' + sign_('ticket:' + id); }

function sign_(text) {
  const bytes = Utilities.computeHmacSha256Signature(text, secret_());
  return Utilities.base64EncodeWebSafe(bytes).replace(/=+$/, '').slice(0, 16);
}

function parseToken_(raw) {
  raw = String(raw || '').trim();
  const m = raw.match(/[?&]t=([^&#]+)/);
  const token = m ? decodeURIComponent(m[1]) : raw;
  const parts = token.split('.');
  if (parts.length !== 2 || !parts[0] || sign_('ticket:' + parts[0]) !== parts[1]) return { ok: false, reason: 'INVALID' };
  return { ok: true, id: parts[0] };
}

// QR image for the email, made on the server (QRLib.gs) — no outside service sees the ticket codes.
function qrImage_(text) {
  const q = qrcode(0, 'M');
  q.addData(text);
  q.make();
  return q;
}

function qrDataUrl_(text) { return qrImage_(text).createDataURL(8, 4); }

function qrBlob_(text, name) {
  const b64 = qrDataUrl_(text).split(',')[1];
  return Utilities.newBlob(Utilities.base64Decode(b64), 'image/gif', name + '.gif');
}


// ====== 9) STAFF: CHECK-IN ======
// Backup when a guest's phone is not working: look up by ticket ID or booking ID (ORD-…)
function lookupTicket_(id) {
  id = String(id || '').trim().toUpperCase();
  let orderId = id;
  if (id.indexOf('JWA-') === 0) {
    const t = find_('Tickets', 'TicketID', id);
    if (!t) return { found: false };
    orderId = t.OrderID;
  }
  const o = find_('Orders', 'OrderID', orderId);
  if (!o) return { found: false };
  return {
    found: true, orderId: o.OrderID, name: o.Name, phone: o.Phone, dateLabel: dateLabel_(o.EventDate), status: o.Status,
    tickets: findAll_('Tickets', 'OrderID', o.OrderID).map(t => ({ id: t.TicketID, label: t.Label, type: t.Type,
                                                                   status: t.Status, usedAt: fmt_(t.UsedAt) })),
  };
}

// Looks a ticket up WITHOUT checking it in.
function previewTicket_(id) {
  const t = find_('Tickets', 'TicketID', id);
  if (!t) return { ok: false, reason: 'NOT_FOUND' };
  const group = findAll_('Tickets', 'OrderID', t.OrderID);
  const today = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd');
  return {
    ok: true, id: t.TicketID, orderId: t.OrderID, holder: t.Holder, label: t.Label, type: t.Type,
    kidAge: CONFIG.KID_AGE_LABEL, status: t.Status, usedAt: fmt_(t.UsedAt),
    dateLabel: dateLabel_(t.EventDate), wrongDay: t.EventDate !== today,
    groupIn: group.filter(g => g.Status === 'USED').length, groupTotal: group.length,
  };
}

function doCheckIn_(id, method) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    delete ROWS_.Tickets;                // read fresh inside the lock (another door may have just admitted)
    const t = find_('Tickets', 'TicketID', id);
    if (!t) return { ok: false, reason: 'NOT_FOUND' };
    const info = { id: t.TicketID, holder: t.Holder, label: t.Label, type: t.Type,
                   kidAge: CONFIG.KID_AGE_LABEL, dateLabel: dateLabel_(t.EventDate) };
    if (t.Status === 'USED') return Object.assign(info, { ok: false, reason: 'ALREADY_USED', usedAt: fmt_(t.UsedAt) });
    if (t.Status === 'CANCELLED') return Object.assign(info, { ok: false, reason: 'CANCELLED' });
    if (t.Status !== 'PAID') return Object.assign(info, { ok: false, reason: 'NOT_PAID' });

    update_('Tickets', t._row, { Status: 'USED', UsedAt: new Date(), Notes: addNote_(t.Notes, 'Checked in (' + method + ')') });
    SpreadsheetApp.flush();

    const group = findAll_('Tickets', 'OrderID', t.OrderID);
    const today = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd');
    return Object.assign(info, {
      ok: true, wrongDay: t.EventDate !== today,
      groupIn: group.filter(g => g.Status === 'USED').length, groupTotal: group.length,
    });
  } finally {
    lock.releaseLock();
  }
}

// The PIN is only typed at login. Too many wrong PINs pause new logins for 10 minutes,
// but phones that are already logged in keep scanning (they use their session key).
function checkPin_(pin) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('pinFails') || 0);
  if (fails >= 20) throw new Error('Too many wrong PIN attempts. Wait 10 minutes.');
  if (!staffPin_() || String(pin || '').trim() !== staffPin_()) {
    cache.put('pinFails', String(fails + 1), 600);
    throw new Error('Wrong staff PIN.');
  }
}

function staffPin_() { return PropertiesService.getScriptProperties().getProperty('STAFF_PIN') || ''; }

// Session key = date + signature of (date + current PIN). Nothing is stored. It works until the
// end of the next day (an event night runs past midnight), and stops working when the PIN changes.
function newSession_() {
  const day = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd');
  return day + '.' + sign_('staff:' + day + ':' + staffPin_());
}

function checkStaff_(b) {
  const parts = String(b.session || '').split('.');
  const today = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd');
  const yesterday = Utilities.formatDate(new Date(Date.now() - 864e5), CONFIG.TIMEZONE, 'yyyy-MM-dd');
  if (parts.length === 2 && (parts[0] === today || parts[0] === yesterday) && staffPin_() &&
      sign_('staff:' + parts[0] + ':' + staffPin_()) === parts[1]) return;
  throw new Error('LOGIN_AGAIN');
}

function stats_() {
  const today = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd');
  const tickets = rows_('Tickets').filter(t => t.Status === 'PAID' || t.Status === 'USED');
  return {
    today,
    dates: CONFIG.DATES.map(d => {
      const list = tickets.filter(t => t.EventDate === d.value);
      const used = list.filter(t => t.Status === 'USED');
      return {
        value: d.value, label: d.label, total: list.length, checkedIn: used.length,
        adults: list.filter(t => t.Type === 'Adult').length, kids: list.filter(t => t.Type === 'Kid').length,
        adultsIn: used.filter(t => t.Type === 'Adult').length, kidsIn: used.filter(t => t.Type === 'Kid').length,
      };
    }),
  };
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}


// ====== 10) SHEET HELPERS ======
function sh_(name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw new Error('Sheet "' + name + '" not found — run setup() first.');
  return sh;
}

// Each request reads a sheet at most once: rows are kept in ROWS_ until the request ends.
// update_ keeps them up to date; adding rows (addRows_) clears them.
const ROWS_ = {};

function rows_(name) {
  if (!ROWS_[name]) ROWS_[name] = readRows_(name);
  return ROWS_[name];
}

function readRows_(name) {
  const sh = sh_(name), h = TABLES[name], last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, h.length).getValues().map((v, i) => {
    const o = { _row: i + 2 };
    h.forEach((k, j) => {
      let x = v[j];
      if (k === 'EventDate') x = normDate_(x);
      else if (typeof x === 'string') x = x.replace(/^'/, '');
      o[k] = x;
    });
    o.Phone = o.Phone !== undefined ? String(o.Phone) : o.Phone;
    return o;
  });
}

function find_(name, col, value) {
  if (!value) return null;
  return rows_(name).find(r => String(r[col]) === String(value)) || null;
}

function findAll_(name, col, value) {
  return rows_(name).filter(r => String(r[col]) === String(value));
}

function update_(name, rowNum, patch) {
  const sh = sh_(name), h = TABLES[name];
  Object.keys(patch).forEach(k => sh.getRange(rowNum, h.indexOf(k) + 1).setValue(patch[k]));
  const r = ROWS_[name] && ROWS_[name].find(x => x._row === rowNum);
  if (r) Object.assign(r, patch);
}

function updateWhere_(name, col, value, patch) {
  const r = find_(name, col, value);
  if (r) update_(name, r._row, patch);
}

function seatsLeft_(date) {
  const holdMs = CONFIG.PENDING_HOLD_MINUTES * 60 * 1000, now = Date.now();
  let taken = 0;
  rows_('Orders').forEach(o => {
    if (o.EventDate !== date) return;
    const people = Number(o.Adults || 0) + Number(o.Kids || 0);
    if (o.Status === 'PAID') taken += people;
    else if (o.Status === 'PENDING' && o.CreatedAt instanceof Date && now - o.CreatedAt.getTime() < holdMs) taken += people;
  });
  return CONFIG.CAPACITY_PER_DATE - taken;
}


// ====== 11) OTHER HELPERS ======
// Accepts 05XXXXXXXX, 5XXXXXXXX, +9665XXXXXXXX, 009665XXXXXXXX, 9665XXXXXXXX,
// with spaces/dashes and Arabic digits (٠٥٥…). Returns '05XXXXXXXX', or '' if not a valid Saudi mobile.
function normalizeSaudiMobile_(raw) {
  let s = String(raw || '')
    .replace(/[٠-٩]/g, d => String(d.charCodeAt(0) - 0x0660))   // Arabic-Indic digits
    .replace(/[۰-۹]/g, d => String(d.charCodeAt(0) - 0x06F0))   // Persian digits
    .replace(/[\s\-().]/g, '');
  if (/^\+966/.test(s)) s = s.slice(4);
  else if (/^00966/.test(s)) s = s.slice(5);
  else if (/^966/.test(s)) s = s.slice(3);
  if (/^5\d{8}$/.test(s)) s = '0' + s;
  return /^05\d{8}$/.test(s) ? s : '';
}

function newId_(prefix, n) {
  const abc = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  let s = '';
  for (let i = 0; i < n; i++) s += abc[Math.floor(Math.random() * abc.length)];
  return prefix + s;
}

function newKey_() { return Utilities.getUuid().replace(/-/g, ''); }

function addNote_(cur, note) {
  return (cur ? cur + ' | ' : '') + Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd/MM HH:mm') + ' ' + note;
}

function normDate_(v) {
  return v instanceof Date ? Utilities.formatDate(v, CONFIG.TIMEZONE, 'yyyy-MM-dd') : String(v).replace(/^'/, '');
}

function dateLabel_(value) {
  const d = CONFIG.DATES.find(x => x.value === value);
  return d ? d.label : value;
}

function fmt_(d) { return d instanceof Date ? Utilities.formatDate(d, CONFIG.TIMEZONE, 'dd MMM yyyy, HH:mm') : ''; }

function secret_() {
  const s = PropertiesService.getScriptProperties().getProperty('SIGNING_SECRET');
  if (!s) throw new Error('Run setup() first.');
  return s;
}

// This script's own /exec URL (HALA sends its webhook here).
function appUrl_() { return CONFIG.APP_URL || ScriptApp.getService().getUrl(); }

// Links that guests open are on the website.
function orderUrl_(o) {
  return CONFIG.SITE_URL + 'tickets.html?order=' + encodeURIComponent(o.OrderID) + '&k=' + encodeURIComponent(o.OrderKey);
}

function ticketUrl_(t) {
  return CONFIG.SITE_URL + 'tickets.html?ticket=' + encodeURIComponent(t.TicketID) + '&k=' + encodeURIComponent(t.AccessKey);
}

function safeCell_(s) { return /^[=+\-@]/.test(s) ? "'" + s : s; }   // stop formula injection

function esc_(s) {
  return String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

// Event details the booking form shows (prices, dates, names) — kept here so there is one place to edit them.
function publicConfig_() {
  return {
    eventName: CONFIG.EVENT_NAME, eventNameAr: CONFIG.EVENT_NAME_AR, organizer: CONFIG.ORGANIZER, dates: CONFIG.DATES,
    priceAdult: CONFIG.PRICE_ADULT_SAR, priceKid: CONFIG.PRICE_KID_SAR,
    kidAge: CONFIG.KID_AGE_LABEL, kidAgeAr: CONFIG.KID_AGE_LABEL_AR,
    minAdults: CONFIG.MIN_ADULTS, maxPerType: CONFIG.MAX_PER_TYPE,
    holdMinutes: CONFIG.PENDING_HOLD_MINUTES,
    testMode: CONFIG.PAYMENT_MODE === 'TEST',
  };
}
