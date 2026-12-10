# JWA Gathering Night — Online Tickets

The website runs on **GitHub Pages**. A small **Google Apps Script** stays behind it,
only for the things a website can't do safely on its own: saving bookings in the Google Sheet,
HALA payments, emailing tickets and checking tickets at the door.

| Folder | What it is |
|---|---|
| `docs/` | The website, served by GitHub Pages |
| `apps-script/` | The back end. Copy these files into the Apps Script project of the Google Sheet |

**Website pages** (`https://aaaj-sssd.github.io/jwa-tickets/`):

| Page | Who | What |
|---|---|---|
| `index.html` | Buyers | Booking form (share this link) |
| `testpay.html` | Buyers | Fake payment page, used only while `PAYMENT_MODE` is `'TEST'` |
| `done.html` | Buyers | Where HALA sends buyers back after paying |
| `tickets.html` | Guests | Their QR tickets (linked from the email) |
| `scan/` | Staff | Door scanner (staff PIN) |

## 1. Update Apps Script (once)
Open the Google Sheet → **Extensions → Apps Script**.
1. Replace `Code.gs` and `Payment.gs` with the files in `apps-script/`.
   Keep `QRLib.gs` and `Logos.gs` (they are unchanged; copies are in `apps-script/`).
2. Delete the HTML files: `Styles`, `Form`, `Ticket`, `Scan`, `Verify`, `MockPay`, `Message`.
   The website has replaced them.
3. At the top of `Code.gs`, check `SITE_URL`. It must be the website address, ending in `/`.
4. **Deploy → Manage deployments → Edit (pencil) → Version: New version → Deploy.**
   Edit the existing deployment, so the `/exec` link stays the same. A *new* deployment gets a new link.

If this is a new Sheet, run **setup** once first (it creates the sheets, the signing key and the staff PIN).

## 2. Point the website at the script
Open `docs/config.js` and paste the `/exec` link from step 1:

    var API_URL = 'https://script.google.com/macros/s/…/exec';

**This must be the link of the same Apps Script project that sent the tickets.**
Each project has its own signing key, so tickets from one project show
"Not a ticket for this event" if they're scanned against another.

## 3. Test (PAYMENT_MODE = 'TEST')
Open the website → book 2 adults + 1 kid with your own email → **Continue to payment** →
**Simulate successful payment** → check the email → open the tickets on your phone →
scan them on another phone at `…/jwa-tickets/scan/` → scan one again to see **Already used**.

## 4. Go live with HALA
Follow the steps at the top of `apps-script/Payment.gs`. Two addresses to give HALA:
- **Callback / webhook URL:** your Apps Script `/exec` link (payments are confirmed here).
- **Return URL** is set automatically: buyers come back to `done.html` on the website.

## Staff at the door
Open `https://aaaj-sssd.github.io/jwa-tickets/scan/` in Safari (iPhone) or Chrome (Android),
enter the staff PIN and the door name, and allow the camera. The PIN is in the Sheet: **🎟 Tickets → Show staff PIN**.
Hold the phone 20–30 cm from the code. Scanning only shows the guest; nothing is saved until you tap **Admit**.

## Changing things later
- **Prices, dates, capacity, event names:** `CONFIG` at the top of `Code.gs`, then deploy a new version.
  The booking form reads them from there.
- **Website look or text:** edit the files in `docs/`, then commit and push. The site updates in 1–2 minutes.
