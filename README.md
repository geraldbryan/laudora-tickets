# Laudora 2027 · Tiket

Ticketing for **Laudora 2027 — CALLED: The Journey to Holiness** (Paduan Suara OMK St. Laurensius Deo Gratias).
Free seating, ticket categories (Gold, Silver, …), QRIS payments through InterActive (Midtrans as an alternative), automatic e-ticket emails with a QR code, and a door check-in page.

```
docs/          Static site, served by GitHub Pages
  index.html   Ticket page: pick category + quantity, go to payment
  tiket.html   QRIS payment code, order status and e-ticket (link in the email)
  checkin.html Door check-in for the committee (PIN, QR scan or code entry)
  config.js    URL of the Apps Script web app
apps-script/   Backend, bound to the Google Sheet
  Code.js      API, payments, emails, background sync
  qrcode.js    qrcode-generator 1.4.4 (MIT, Kazuhiko Arase) for the QR in emails
```

## How it works

1. A buyer picks tickets and fills in name, email and WhatsApp.
2. The Apps Script reserves the tickets (under a lock, so quotas are never oversold) and writes a `MENUNGGU` row to the **Pesanan** tab.
3. The ticket page shows a QRIS code for the exact total, valid for 30 minutes. InterActive's webhook (or the page's own check, at most every 75 seconds per invoice) makes the script ask InterActive's status API; if paid, the row becomes `LUNAS` and the e-ticket is emailed. The webhook is unsigned, so it is never trusted by itself.
4. A trigger every 5 minutes re-checks pending payments, expires unpaid orders, and emails any `LUNAS` row that has no email yet. That means the committee can type `LUNAS` on a row by hand (cash, transfer, complimentary tickets) and the ticket goes out automatically.
5. At the door, `checkin.html` scans the QR (one QR covers the whole group) and records how many people entered.

## Committee: day-to-day in the Google Sheet

| Tab | What to change |
|---|---|
| **Pengaturan** | `sales_open` (TRUE to open sales), capacity, max tickets per order, payment window, check-in PIN, WhatsApp, site URL |
| **Kategori** | Name, price, quota (leave empty if not decided yet; it then shares the total capacity), description, active |
| **Pesanan** | Every order. Status values: `MENUNGGU`, `LUNAS`, `KEDALUWARSA`, `DIBATALKAN`, `GAGAL` |

Menu **Laudora** in the Sheet: set up sheets, set InterActive or Midtrans keys, sync payments now, resend a ticket for the selected row.

## One-time setup

1. **Apps Script**: `npx @google/clasp login`, then `npx @google/clasp create --type sheets --title "Laudora 2027 Tiket" --rootDir apps-script` and `npx @google/clasp push`.
2. Open the Sheet → menu **Laudora → Siapkan sheet** (approve the permissions once).
3. **Deploy** the web app: Apps Script editor → Deploy → New deployment → Web app, execute as *Me*, access *Anyone*. Copy the `/exec` URL into `docs/config.js`.
4. **InterActive QRIS**: Open API access is needed on top of the merchant account (apply at https://qris.interactive.co.id/homepage/open-api). In the Sheet use **Laudora → Atur kunci InterActive QRIS** (APIKEY + mID), then ask InterActive to set the webhook URL to the `/exec` URL. API docs: https://qris.online/api-doc/
5. Put the GitHub Pages address in `site_url` (tab Pengaturan).
6. Before opening sales, buy one cheap test ticket: production QRIS charges real money and cannot be refunded through the API.

To use Midtrans instead: **Laudora → Atur kunci Midtrans** (this also sets `payment_provider` to `midtrans`), and set *Payment Notification URL* in its dashboard to the `/exec` URL.

## Limits to keep in mind

- Emails go out from the Google account that deployed the script: about 100/day on a free Gmail account, 1,500/day on Google Workspace.
- Apps Script handles around 30 requests at the same time; fine for a parish concert, but avoid announcing sales in one huge broadcast without testing.
