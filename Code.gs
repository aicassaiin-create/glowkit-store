/**
 * GLOWKIT 7-IN-1 — ORDER BACKEND (Google Apps Script)
 * Saves store orders to your Google Sheet + serves your code-login admin.
 *
 * SETUP (5 minutes, your taps):
 * 1. Go to sheets.google.com -> Blank spreadsheet. Name it: GlowKit Orders
 * 2. Extensions -> Apps Script. Delete the sample code, paste ALL of this file.
 * 3. OWNER_EMAIL below is prefilled with aicassai.in@gmail.com (your Razorpay
 *    account email). Keep it, or change it to the inbox you check most.
 * 4. Run the function "setup" once (Run button). Approve permissions.
 *    It creates the Orders sheet and asks you to set your admin code:
 *    after running, open Project Settings (gear) -> Script Properties ->
 *    Add property:  ADMIN_CODE  =  your secret code (6+ characters).
 * 5. Deploy -> New deployment -> type: Web app.
 *    Execute as: Me.  Who has access: Anyone.  Deploy.
 * 6. Copy the Web app URL (ends with /exec). Send that URL to Muse.
 *    Muse wires it into the store page and admin page.
 * 7. DIRECT CHECKOUT (address -> Payment Options, no middle page):
 *    In Razorpay Dashboard -> Settings -> API Keys, generate/copy your
 *    Key Id and Key Secret. In Apps Script Project Settings -> Script
 *    Properties add:  RAZORPAY_KEY_ID = your Key Id,
 *    RAZORPAY_KEY_SECRET = your Key Secret. Never send the secret in chat.
 *    Test first with Test Mode keys, then swap to Live keys.
 *
 * SECURITY: The admin code lives in Script Properties (server side).
 * Anyone without the code gets "unauthorized" — addresses never leak.
 * Change the code anytime in Script Properties; no redeploy needed.
 * Never share the Sheet link publicly. The Sheet itself stays private
 * to your Google login.
 */

var OWNER_EMAIL = 'aicassai.in@gmail.com'; // order alerts go here (change if needed)
var SPREADSHEET_ID = '1f2dO_5tumAdzZuHt1YH31Njgphr7o1bjG2lNKnKlBLc'; // GlowKit Orders sheet (works bound or standalone)
function ss_() { return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(SPREADSHEET_ID); }
var SHEET_NAME = 'Orders';
var PRICE_PREPAID = 399;
var PRICE_COD = 499;
var PRICE_PLANNER_ADDON = 99; // COD only; prepaid includes planner free
var MAX_QTY = 3; // matches store page cap + the 3 Razorpay pages (399/718/1017)

var HEADERS = ['OrderID','CreatedAt','Name','Mobile','AltMobile','Email','PIN','Address',
  'City','State','Landmark','Qty','PaymentType','PlannerAddon','Total',
  'PaymentStatus','OrderStatus','CallAttempts','CallNotes','MeeshoOrderId',
  'TrackingNote','UpdatedAt','RazorpayOrderId','RazorpayPaymentId'];

function setup() {
  var ss = ss_();
  var sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  sh.clear();
  sh.appendRow(HEADERS);
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('ADMIN_CODE')) {
    props.setProperty('ADMIN_CODE', 'CHANGE-ME-NOW');
  }
  return 'Setup done. Now set ADMIN_CODE in Script Properties, then Deploy.';
}

function sheet_() {
  var sh = ss_().getSheetByName(SHEET_NAME);
  if (!sh) { setup(); sh = ss_().getSheetByName(SHEET_NAME); }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function makeOrderId_() {
  var t = Date.now().toString(36).toUpperCase().slice(-4);
  var r = Math.floor(1000 + Math.random() * 9000);
  return 'GLOW-' + t + r;
}

/* ---------- CUSTOMER ORDER (store page POSTs here) ---------- */
function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var d = JSON.parse(e.postData.contents || '{}');

    // Dashboard sync (POST so the admin code never travels in a URL):
    // {action:'list', code:'...'} -> orders + visits for the admin dashboard.
    if (d.action === 'list') {
      if (!codeOk_(d.code)) return json_({ ok: false, error: 'unauthorized' });
      return json_(listPayload_());
    }
    // Visit beacon: store page pings {type:'visit'} once per session so
    // visits can be counted alongside orders (feeds the dashboard Visits panel).
    // Payment verification callback from the store after Razorpay Checkout.
    if (d.action === 'verify_payment') {
      return verifyPayment_(d);
    }
    if (d.type === 'visit') {
      var ss = ss_();
      var vs = ss.getSheetByName('Visits') || ss.insertSheet('Visits');
      if (vs.getLastRow() === 0) vs.appendRow(['VisitedAt', 'Source', 'Page']);
      vs.appendRow([new Date(), String(d.source || 'direct'), String(d.page || 'store')]);
      return json_({ ok: true, visit: true });
    }
    var name = String(d.name || '').trim();
    var mobile = String(d.mobile || '').replace(/\D/g, '').slice(-10);
    var email = String(d.email || '').trim().slice(0, 120); // optional, for planner delivery
    var pin = String(d.pin || '').replace(/\D/g, '');
    var address = String(d.address || '').trim();
    var city = String(d.city || '').trim();
    var state = String(d.state || '').trim();
    var qty = Math.max(1, Math.min(MAX_QTY, parseInt(d.qty, 10) || 1));
    var payType = (d.paymentType === 'COD') ? 'COD' : 'Prepaid';
    var addon = (payType === 'COD' && d.plannerAddon === true);

    if (name.length < 2) return json_({ ok: false, error: 'Please enter your name.' });
    if (mobile.length !== 10) return json_({ ok: false, error: 'Enter a valid 10-digit mobile number.' });
    if (pin.length !== 6) return json_({ ok: false, error: 'Enter a valid 6-digit PIN code.' });
    if (address.length < 10) return json_({ ok: false, error: 'Please enter your full address.' });
    if (!city || !state) return json_({ ok: false, error: 'Please enter city and state.' });

    var unit = (payType === 'COD') ? PRICE_COD : PRICE_PREPAID;
    // Bundle discounts (owner pricing, 21 Dec): 2 sets = 10% off, 3+ sets = 15% off.
    var discountRate = (qty >= 3) ? 0.15 : (qty === 2 ? 0.10 : 0);
    var total = Math.round(unit * qty * (1 - discountRate)) + (addon ? PRICE_PLANNER_ADDON : 0);

    var sh = sheet_();
    var now = new Date();

    // Duplicate guard: same mobile + total within 2 minutes = same order.
    // (Mobile = column index 3, Total = column index 14 with the Email column.)
    var rows = sh.getDataRange().getValues();
    for (var i = rows.length - 1; i >= 1; i--) {
      if (String(rows[i][3]) === mobile && Number(rows[i][14]) === total) {
        var created = new Date(rows[i][1]);
        if (now - created < 120000) {
          var dup = { ok: true, orderId: rows[i][0], total: total, duplicate: true };
          var dupRzp = String(rows[i][22] || '');
          var dupKey = PropertiesService.getScriptProperties().getProperty('RAZORPAY_KEY_ID') || '';
          if (dupRzp && dupKey) { dup.razorpayOrderId = dupRzp; dup.keyId = dupKey; dup.amount = total * 100; }
          return json_(dup);
        }
        break;
      }
    }

    var orderId = makeOrderId_();
    var status = (payType === 'COD') ? 'COD Call Pending' : 'New';
    var payStatus = (payType === 'COD') ? 'Pay on delivery' : 'Payment pending';
    // Direct checkout: create the Razorpay order server-side so the store
    // can open Razorpay Checkout straight on Payment Options (no middle page).
    var rzpOrderId = '', rzpKeyId = '';
    if (payType === 'Prepaid') {
      var rzp = createRazorpayOrder_(total, orderId, mobile);
      if (rzp) { rzpOrderId = rzp.id; rzpKeyId = rzp.keyId; }
    }
    sh.appendRow([orderId, now, name, mobile, String(d.altMobile || ''), email, pin, address,
      city, state, String(d.landmark || ''), qty, payType, addon ? 'Yes' : 'No', total,
      payStatus, status, 0, '', '', '', now, rzpOrderId, '']);

    try {
      MailApp.sendEmail(OWNER_EMAIL,
        'New GlowKit order ' + orderId + ' — Rs ' + total + ' (' + payType + ')',
        'Order ' + orderId + '\n' + name + ' | ' + mobile +
        (email ? ' | ' + email : '') + '\nQty ' + qty +
        ' | ' + payType + ' | Total Rs ' + total + ' (free delivery, taxes included)\n' + address + ', ' + city +
        ' ' + pin + ', ' + state + '\n\n' +
        (payType === 'COD' ? 'COD: call to verify before dispatch. Send planner on WhatsApp after delivery payment if add-on was paid.'
                           : 'Prepaid: confirm payment received in Razorpay, send the free planner PDF on WhatsApp to the order mobile, then dispatch. No verification call needed.'));
    } catch (mailErr) { /* order is saved even if email fails */ }

    var resp = { ok: true, orderId: orderId, total: total, paymentType: payType };
    if (rzpOrderId) { resp.razorpayOrderId = rzpOrderId; resp.keyId = rzpKeyId; resp.amount = total * 100; }
    return json_(resp);
  } catch (err) {
    return json_({ ok: false, error: 'Order could not be saved. Please try again.' });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- RAZORPAY DIRECT CHECKOUT ---------- */
function createRazorpayOrder_(totalRupees, orderId, mobile) {
  var props = PropertiesService.getScriptProperties();
  var keyId = props.getProperty('RAZORPAY_KEY_ID') || '';
  var secret = props.getProperty('RAZORPAY_KEY_SECRET') || '';
  if (!keyId || !secret) return null; // store falls back to Payment Page links
  try {
    var res = UrlFetchApp.fetch('https://api.razorpay.com/v1/orders', {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: 'Basic ' + Utilities.base64Encode(keyId + ':' + secret) },
      payload: JSON.stringify({
        amount: Math.round(totalRupees * 100),
        currency: 'INR',
        receipt: orderId,
        notes: { orderId: orderId, mobile: mobile }
      }),
      muteHttpExceptions: true
    });
    var body = JSON.parse(res.getContentText() || '{}');
    if (body && body.id) return { id: body.id, keyId: keyId };
  } catch (e) { /* fall back to Payment Page */ }
  return null;
}

function verifyPayment_(d) {
  var props = PropertiesService.getScriptProperties();
  var secret = props.getProperty('RAZORPAY_KEY_SECRET') || '';
  var rzpOrderId = String(d.razorpay_order_id || '');
  var rzpPaymentId = String(d.razorpay_payment_id || '');
  var signature = String(d.razorpay_signature || '');
  if (!secret || !rzpOrderId || !rzpPaymentId || !signature) {
    return json_({ ok: false, error: 'Payment could not be verified.' });
  }
  var expected = Utilities.computeHmacSha256Signature(rzpOrderId + '|' + rzpPaymentId, secret)
    .map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
  if (expected !== signature) return json_({ ok: false, error: 'Payment signature mismatch.' });

  var sh = sheet_();
  var rows = sh.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][22] || '') === rzpOrderId) {
      var col = function (h) { return HEADERS.indexOf(h) + 1; };
      sh.getRange(i + 1, col('PaymentStatus')).setValue('Paid');
      sh.getRange(i + 1, col('OrderStatus')).setValue('Paid - Dispatch');
      sh.getRange(i + 1, col('RazorpayPaymentId')).setValue(rzpPaymentId);
      sh.getRange(i + 1, col('UpdatedAt')).setValue(new Date());
      try {
        MailApp.sendEmail(OWNER_EMAIL,
          'GlowKit payment received — ' + rows[i][0] + ' Rs ' + rows[i][14],
          'Payment verified for order ' + rows[i][0] + ' (' + rows[i][2] + ', ' + rows[i][3] + ').\n' +
          'Send the free Glow-Up Planner PDF on WhatsApp to the order mobile, then dispatch. No verification call needed.');
      } catch (mailErr) { /* payment is recorded even if email fails */ }
      return json_({ ok: true, orderId: rows[i][0], paid: true });
    }
  }
  return json_({ ok: false, error: 'Order not found for payment.' });
}

/* ---------- ADMIN (code checked on the server) ---------- */
function codeOk_(code) {
  var saved = PropertiesService.getScriptProperties().getProperty('ADMIN_CODE') || '';
  // The setup placeholder must never work as a real code.
  if (saved === 'CHANGE-ME-NOW') return false;
  return saved.length >= 4 && String(code || '') === saved;
}

function listPayload_() {
  var sh = sheet_();
  var rows = sh.getDataRange().getValues();
  var orders = [];
  for (var i = rows.length - 1; i >= 1; i--) {
    var o = {};
    HEADERS.forEach(function (h, c) { o[h] = rows[i][c]; });
    o.CreatedAt = new Date(o.CreatedAt).toISOString();
    o.UpdatedAt = new Date(o.UpdatedAt).toISOString();
    orders.push(o);
  }
  var visits = [];
  var vs = ss_().getSheetByName('Visits');
  if (vs && vs.getLastRow() > 1) {
    var vrows = vs.getDataRange().getValues();
    for (var k = vrows.length - 1; k >= 1 && visits.length < 500; k--) {
      visits.push({ VisitedAt: new Date(vrows[k][0]).toISOString(),
        Source: vrows[k][1], Page: vrows[k][2] });
    }
  }
  return { ok: true, orders: orders, visits: visits };
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (!codeOk_(p.code)) return json_({ ok: false, error: 'unauthorized' });

  var sh = sheet_();
  var rows = sh.getDataRange().getValues();

  if (p.action === 'list') {
    return json_(listPayload_());
  }

  if (p.action === 'update') {
    var id = String(p.id || '');
    for (var j = 1; j < rows.length; j++) {
      if (String(rows[j][0]) === id) {
        var col = function (h) { return HEADERS.indexOf(h) + 1; };
        if (p.status) sh.getRange(j + 1, col('OrderStatus')).setValue(p.status);
        if (p.paymentStatus) sh.getRange(j + 1, col('PaymentStatus')).setValue(p.paymentStatus);
        if (p.callNotes !== undefined) sh.getRange(j + 1, col('CallNotes')).setValue(p.callNotes);
        if (p.callAttempts !== undefined) sh.getRange(j + 1, col('CallAttempts')).setValue(Number(p.callAttempts) || 0);
        if (p.meeshoOrderId !== undefined) sh.getRange(j + 1, col('MeeshoOrderId')).setValue(p.meeshoOrderId);
        if (p.trackingNote !== undefined) sh.getRange(j + 1, col('TrackingNote')).setValue(p.trackingNote);
        sh.getRange(j + 1, col('UpdatedAt')).setValue(new Date());
        return json_({ ok: true, orderId: id });
      }
    }
    return json_({ ok: false, error: 'Order not found.' });
  }

  return json_({ ok: false, error: 'Unknown action.' });
}
