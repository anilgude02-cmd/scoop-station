# Scoop Station
React + Vite + Express. Node 20+ recommended.

1. `npm install`
2. `cp .env.example .env` and set a strong ADMIN_PASSWORD.
3. `npm run dev` then open http://localhost:5173 (customer) or http://localhost:5173/admin (staff).
4. Production: `npm run build` then `npm start`. Serve behind HTTPS for camera access and secure transport. Use one server instance with persistent disk for data/orders.json; back up this file. Do not use ephemeral/serverless storage.

Optional live Google Sheets: enable Sheets API in Google Cloud, create service account and credentials JSON, create a spreadsheet with a tab named Orders, share it with the service account as Editor, set GOOGLE_SHEET_ID and GOOGLE_APPLICATION_CREDENTIALS (absolute path) in .env. Never commit credentials. The sheet is a one-way mirror, updated after order/payment/delivery changes; Excel export is always available from the admin page. Sync failures are shown in dashboard and next mutation retries full mirror. Do not manually edit mirror. 

Menu and sample photo URLs are in server/index.js. Replace with actual stall photos and prices. Payment is manually confirmed after receiving cash/UPI; no payment gateway. QR contains random order ID only. Admin sessions expire after eight hours or server restart. Test ordering, scanning, payment, repeat scan, delivery and Excel export before event. Camera requires localhost or HTTPS; manual token entry is fallback. Keep spreadsheet private and delete customer details when no longer needed. 

V2 visual update: featured flavour selector, menu search, price and cart filters, editorial styling. Backend unchanged.
