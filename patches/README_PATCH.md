# Patch PKS Semarang & PKS Tegal -> quotation-to-ts_V6.html (branch v2)

Cara buat: V6 dijalankan pada data live (STAFF + harga ADMIN), hasilnya dibandingkan sel-per-sel dengan sheet live.
ID/URL 4 file tidak berubah. Input tidak ditimpa: progres, pelaksana, tarif, harga, SETUP!B3/B5, DATA STAF, tanggal.

Urutan per proyek:
1. STAFF: Extensions > Apps Script > tempel `PATCH_PKS_<PROYEK>_STAFF.gs` > jalankan `terapkanPatch`.
2. ADMIN: sama, `PATCH_PKS_<PROYEK>_ADMIN.gs` (struktur NILAI PROGRES / REKAP / SETUP / PERUBAHAN).
3. ADMIN: ganti isi script dengan `SINKRON_PKS_<PROYEK>_ADMIN.gs` (V6), Save, muat ulang sheet.
4. ADMIN: menu Sinkron > Sinkron sekarang (harus OK).
5. ADMIN: menu Tarif > Upgrade / perbarui. Ini membuat BOBOT PEK, AHS, AHSP, MATERIAL dan memindahkan tarif lama ke upah per pekerjaan (ada cek total + rollback otomatis).

Tiap patch: cek ID file -> backup Drive -> terapkan -> verifikasi -> catat di PATCH LOG. Aman diulang.
PERUBAHAN PEKERJAAN (STAFF) dan PERUBAHAN (Rp) (ADMIN) dibangun ulang dari data manual yang ada.
Sheet BOBOT PEK/AHS/AHSP/MATERIAL (ADMIN) sengaja tidak dibuat patch: dibuat oleh menu Tarif milik V6 supaya tarif lama termigrasi.
