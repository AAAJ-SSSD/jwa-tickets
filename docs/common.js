// Shared helpers for the guest pages.
const $ = s => document.querySelector(s);
const param = k => new URLSearchParams(location.search).get(k) || '';
const esc = s => { const d = document.createElement('div'); d.textContent = s == null ? '' : String(s); return d.innerHTML; };

// Talks to the Apps Script back end (POST as text/plain → no CORS preflight).
async function api(body) {
  let res;
  try {
    res = await fetch(API_URL, { method: 'POST', body: JSON.stringify(body), headers: { 'Content-Type': 'text/plain;charset=utf-8' } });
  } catch (e) {
    throw new Error('No connection. Please check your internet and try again. · لا يوجد اتصال، حاول مرة أخرى.');
  }
  const data = await res.json();
  if (data.error) throw new Error(data.error);
  return data;
}

// Page header with both logos. size: 'big' (guest pages) or 'small'.
function header(size) {
  return '<div class="hdr ' + size + '">' +
    '<div class="hdr-school"><img src="school_logo.png" alt="Jeddah World Academy logo">' +
    '<span>Jeddah World Academy<br><span dir="rtl">أكاديمية عالم جدة العالمية</span></span></div>' +
    '<img class="hdr-event" src="event_logo.jpg" alt="The Gathering — J.W.A"></div>';
}

// Simple full-card message (replaces the old Message page).
function message(title, body, tone, link) {
  $('#main').innerHTML = header('big') + '<h1>' + esc(title) + '</h1><div class="alert ' + tone + '">' + body + '</div>' +
    (link ? '<a class="btn" href="' + esc(link.href) + '">' + esc(link.text) + '</a>' : '');
}
