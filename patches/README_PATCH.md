# Patch PKS Semarang & PKS Tegal -> HTML terbaru

Sumber: `quotation-to-ts_V2.html` dijalankan pada data live (STAFF + harga ADMIN), hasilnya dibandingkan sel-per-sel dengan sheet live.
ID/URL 4 file tidak berubah. Input tidak ditimpa: progres, pelaksana, tarif, harga, SETUP!B3, DATA STAF, tanggal.

Urutan (per proyek): STAFF dulu, lalu ADMIN.
1. STAFF: Extensions > Apps Script > tempel `PATCH_PKS_<PROYEK>_STAFF.gs` > jalankan `terapkanPatch`.
2. ADMIN: sama dengan `PATCH_PKS_<PROYEK>_ADMIN.gs`.
3. ADMIN: ganti isi script sinkron dengan `SINKRON_PKS_<PROYEK>_ADMIN.gs`, jalankan menu Sinkron > Sinkron sekarang.
Tiap patch: cek ID file -> backup Drive -> terapkan -> verifikasi -> catat di sheet PATCH LOG.

Tidak dipatch (layout live lebih baru dari HTML V2): sheet PERUBAHAN PEKERJAAN / PERUBAHAN (Rp). Isi manualnya ikut sinkron.
