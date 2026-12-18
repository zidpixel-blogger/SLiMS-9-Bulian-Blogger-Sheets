# SLiMS 9 Bulian for Blogger (Google Sheets + Apps Script)

Proyek ini mengadaptasi tampilan dan alur katalog perpustakaan ala **SLiMS 9 Bulian** agar dapat dihosting di **Blogger (`blogspot.com`)** dengan **Google Spreadsheet** sebagai penyimpanan data dan **Google Apps Script** sebagai endpoint API.

## Fitur Utama
- Antarmuka katalog bergaya SLiMS 9 Bulian yang ringan untuk template Blogger.
- Pencarian dan filter data koleksi langsung dari Google Spreadsheet.
- Backend serverless gratis menggunakan Google Apps Script (`doGet` / `doPost`).
- Tanpa perlu menyewa web hosting atau server PHP/MySQL terpisah.

## Arsitektur Singkat
- **Frontend:** Template / Widget HTML, CSS, dan JavaScript di Blogger.
- **API Layer:** Google Apps Script (Web App).
- **Database:** Google Spreadsheet.

## Status Proyek
Dalam pengembangan / eksperimen. Catatan konfigurasi Spreadsheet ID dan deployment Apps Script akan ditambahkan secara bertahap.
