/******************************************************************
 *  PAYMENT — HALA Online Payments adapter
 *
 *  While CONFIG.PAYMENT_MODE = 'TEST', none of the HALA code runs:
 *  buyers go to a fake "test payment" page instead.
 *
 *  To go live:
 *   1. Ask HALA to activate Online Payments and send you the API docs
 *      plus sandbox (test) and live API keys.
 *   2. Script editor → Project Settings → Script properties →
 *      add  HALA_API_KEY = <your key>   (never paste keys into the code)
 *   3. Fill in HALA.BASE_URL and the paths below, and fix the
 *      ⚠ field names so they match HALA's documentation.
 *   4. Set CONFIG.PAYMENT_MODE = 'HALA' in Code.gs and redeploy.
 *   5. Give HALA your callback (webhook) URL:  <web app /exec URL>
 *      (After paying, buyers return to the website page done.html — see CONFIG.SITE_URL.)
 ******************************************************************/

const HALA = {
  BASE_URL:    '',   // ⚠ from HALA docs — use the sandbox URL first
  CREATE_PATH: '',   // ⚠ endpoint that creates a checkout / payment link
  STATUS_PATH: '',   // ⚠ endpoint that returns a payment's status; use {ref} where the payment ID goes
};

function createCheckout_(t) {
  if (CONFIG.PAYMENT_MODE === 'TEST') {
    return {
      url: CONFIG.SITE_URL + 'testpay.html?id=' + encodeURIComponent(t.id) + '&k=' + encodeURIComponent(t.key),
      ref: '',
    };
  }
  return halaCreateCheckout_(t);
}

function halaKey_() {
  const k = PropertiesService.getScriptProperties().getProperty('HALA_API_KEY');
  if (!k || !HALA.BASE_URL) throw new Error('Online payment is not configured yet.');
  return k;
}

// Creates a HALA checkout for one booking (all its tickets) and returns { url, ref }.
// t = { id, key, amount, ref, name, email, phone, date, description }  (built by payObj_ in Code.gs)
function halaCreateCheckout_(t) {
  // After paying, HALA sends the buyer back to the website, which asks this script for the real status.
  const returnUrl = CONFIG.SITE_URL + 'done.html?id=' + encodeURIComponent(t.id) + '&k=' + encodeURIComponent(t.key);

  // ⚠ Field names below are placeholders — rename them to match HALA's API docs.
  const payload = {
    amount:       t.amount,                 // check if HALA expects SAR or halalas (×100)
    currency:     'SAR',
    reference:    t.id,                     // our booking ID (ORD-…), so the webhook can find it
    description:  t.description,
    customer:     { name: t.name, email: t.email, phone: t.phone },
    success_url:  returnUrl,
    failure_url:  returnUrl,
    callback_url: appUrl_(),                // webhook → doPost()
  };

  const res = UrlFetchApp.fetch(HALA.BASE_URL + HALA.CREATE_PATH, {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + halaKey_() },   // ⚠ check HALA's auth header format
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
  });

  const code = res.getResponseCode();
  const body = JSON.parse(res.getContentText() || '{}');
  if (code < 200 || code >= 300) {
    console.error('HALA create error', code, res.getContentText());
    throw new Error('Could not start the payment. Please try again.');
  }
  // ⚠ rename to the fields HALA returns
  return { url: body.checkout_url || body.url, ref: body.id || body.payment_id };
}

// Asks HALA for the real status. Returns 'PAID', 'FAILED' or 'PENDING'.
function halaGetStatus_(t) {
  if (CONFIG.PAYMENT_MODE !== 'HALA' || !t.ref) return 'PENDING';
  const res = UrlFetchApp.fetch(HALA.BASE_URL + HALA.STATUS_PATH.replace('{ref}', encodeURIComponent(t.ref)), {
    method: 'get',
    headers: { Authorization: 'Bearer ' + halaKey_() },
    muteHttpExceptions: true,
  });
  if (res.getResponseCode() !== 200) return 'PENDING';
  const body = JSON.parse(res.getContentText() || '{}');

  // ⚠ match HALA's status values, and also check the amount was the full ticket price
  const st = String(body.status || '').toLowerCase();
  const amountOk = body.amount === undefined || Number(body.amount) >= Number(t.amount);
  if (['paid', 'captured', 'success', 'succeeded', 'approved'].indexOf(st) >= 0 && amountOk) return 'PAID';
  if (['failed', 'declined', 'cancelled', 'canceled', 'expired'].indexOf(st) >= 0) return 'FAILED';
  return 'PENDING';
}

// Pulls our booking ID out of the webhook body. ⚠ match HALA's webhook format.
function halaOrderIdFromWebhook_(body) {
  return body.reference || body.merchant_reference || (body.data && body.data.reference) || '';
}

// Optional safety net: add a time-driven trigger (every 10 minutes) for this function.
// It confirms payments whose webhook or return page was missed.
function reconcilePending() {
  if (CONFIG.PAYMENT_MODE !== 'HALA') return;
  const dayMs = 24 * 60 * 60 * 1000;
  rows_('Orders').forEach(o => {
    if (o.Status === 'PENDING' && o.PaymentRef && o.CreatedAt instanceof Date && Date.now() - o.CreatedAt.getTime() < dayMs) {
      if (halaGetStatus_(payObj_(o)) === 'PAID') markOrderPaid_(o.OrderID, o.PaymentRef, 'reconcile');
    }
  });
}
