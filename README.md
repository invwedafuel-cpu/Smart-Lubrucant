# Smart Lubricant Inventory Management

Google Apps Script + Google Sheets inventory application.

## Hak akses
- User dan Admin: Dashboard, Issued, Received, Transfer Stock, Stock.
- Admin only: List Item, List PO Price, Data Storage, Manajemen User.
- User dapat menginput Issued, Received, dan Transfer Stock.
- Stok hanya menghitung transaksi berstatus APPROVED.

## Approval transaksi
Admin mencari transaksi berdasarkan nomor unik: Issued = MSR Number, Received = SJ Number, Transfer = DD Number. Seluruh item tampil dan diproses dengan satu tombol Approve/Reject per transaksi.

## File
- Code.gs: backend Apps Script.
- Index.html: frontend (buat file HTML bernama Index di Apps Script).
- README.md: panduan ini.

## Deploy
Salin kedua file ke project Apps Script yang terhubung dengan spreadsheet. Pastikan Spreadsheet ID benar. Lalu Deploy > Manage deployments > Edit > New version > Deploy. Uji login, input transaksi, approval, dan stock.

GitHub menyimpan source code; perubahan tidak otomatis deploy ke Apps Script tanpa pipeline clasp/GitHub Actions. Jangan commit password atau token.
