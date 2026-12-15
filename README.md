# Laudora 2027 · Tiket

Ticketing for **Laudora 2027 — CALLED: The Journey to Holiness** (Paduan Suara OMK St. Laurensius Deo Gratias).
Free seating, ticket categories (Gold, Silver, …), Midtrans payments, automatic e-ticket emails with a QR code, and a door check-in page.

```
docs/          Static site, served by GitHub Pages
  index.html   Ticket page: pick category + quantity, pay with Midtrans Snap
  tiket.html   E-ticket / order status (link in the email)
  checkin.html Door check-in for the committee (PIN, QR scan or code entry)
  config.js    URL of the Apps Script web app
apps-script/   Backend, bound to the Google Sheet
  Code.js      API, Midtrans, emails, background sync
  qrcode.js    qrcode-generator 1.4.4 (MIT, Kazuhiko Arase) for the QR in emails
```

## How it works

1. A buyer picks tickets and fills in name, email and WhatsApp.
2. The Apps Script reserves the tickets (under a lock, so quotas are never oversold) and writes a `MENUNGGU` row to the **Pesanan** tab.
3. Midtrans Snap opens. On payment, Midtrans calls the web app; the script confirms with Midtrans' status API, marks the row `LUNAS` and emails the e-ticket.
4. A trigger every 5 minutes re-checks pending payments, expires unpaid orders after `hold_minutes`, and emails any `LUNAS` row that has no email yet. That means the committee can type `LUNAS` on a row by hand (cash, transfer, complimentary tickets) and the ticket goes out automatically.
5. At the door, `checkin.html` scans the QR (one QR covers the whole group) and records how many people entered.

## Committee: day-to-day in the Google Sheet

| Tab | What to change |
|---|---|
| **Pengaturan** | `sales_open` (TRUE to open sales), capacity, max tickets per order, payment window, check-in PIN, WhatsApp, site URL |
| **Kategori** | Name, price, quota (leave empty if not decided yet; it then shares the total capacity), description, active |
| **Pesanan** | Every order. Status values: `MENUNGGU`, `LUNAS`, `KEDALUWARSA`, `DIBATALKAN`, `GAGAL` |

Menu **Laudora** in the Sheet: set up sheets, set Midtrans keys, sync payments now, resend a ticket for the selected row.

## One-time setup

1. **Apps Script**: `npx @google/clasp login`, then `npx @google/clasp create --type sheets --title "Laudora 2027 Tiket" --rootDir apps-script` and `npx @google/clasp push`.
2. Open the Sheet → menu **Laudora → Siapkan sheet** (approve the permissions once).
3. **Deploy** the web app: Apps Script editor → Deploy → New deployment → Web app, execute as *Me*, access *Anyone*. Copy the `/exec` URL into `docs/config.js`.
4. **Midtrans**: create a sandbox account at dashboard.sandbox.midtrans.com, then in the Sheet use **Laudora → Atur kunci Midtrans** (server key + client key). In the Midtrans dashboard set *Payment Notification URL* to the `/exec` URL.
5. Put the GitHub Pages address in `site_url` (tab Pengaturan).
6. When the Midtrans account is approved for production, enter the production keys with the same menu.

## Limits to keep in mind

- Emails go out from the Google account that deployed the script: about 100/day on a free Gmail account, 1,500/day on Google Workspace.
- Apps Script handles around 30 requests at the same time; fine for a parish concert, but avoid announcing sales in one huge broadcast without testing.
