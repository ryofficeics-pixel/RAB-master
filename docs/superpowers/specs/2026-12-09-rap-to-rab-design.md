# RAP → RAB (rap-to-rab_V1.html)

## Tujuan
Varian V7: mulai dari RAP (biaya internal: upah tukang, bahan, alat), tambah margin global → RAB (harga klien) → TS dan semua output V7.

## Keputusan pengguna
- File baru (bukan mode di V7).
- RAP rahasia: tidak boleh terlihat klien.
- Margin: satu persentase global.
- Item RAP dari katalog AHSP; bila tidak ada di AHSP, input manual.

## Pendekatan (yang dipertimbangkan)
1. File baru, generator V7 dipakai ulang (DIPILIH).
2. Mode RAP di dalam V7: V7 sudah besar, makin rumit.
3. RAP di Google Sheet ADMIN saja: tetap butuh V7 untuk TS.

## Desain
- `tools/rap/build.py` menyusun `rap-to-rab_V1.html` dari V7 (makeXlsx, kalender, termin, logo PT) + `ui.html`, `rap.js`, `rap.css`. Patch ke makeXlsx lewat penanda teks yang wajib unik; build gagal bila V7 berubah dan penanda hilang.
- RAP item = (upah/sat + bahan&alat/sat) × volume. Upah/sat = Σ koef tenaga kerja × upah harian. Bahan&alat/sat = Σ koef × harga satuan dasar (harga global per nama+satuan).
- Upah/sat dan bahan/sat bisa diisi manual (menimpa hitungan rincian).
- RAB/sat = ceil(RAP/sat × (1+margin), langkah pembulatan). Grand total: overhead, pembulatan ke bawah, diskon (sama dengan RAB UPDATE V7).
- Output:
  - STAFF / ADMIN / .gs dari makeXlsx V7.
  - ADMIN diisi otomatis:
    - BOBOT PEK: upah/sat per pelaksana + kunci nama (GD), kode AHSP.
    - AHS + MATERIAL: bahan & alat.
    - AHSP: katalog.
    - Sheet baru RAP + RAP RINCIAN: salinan RAP, rekap jenis tukang, per pelaksana, bahan.
  - RAB klien (.xlsx): tanpa RAP/margin.
  - Proyek .json (internal) + simpan otomatis localStorage.

## Batasan (warisan V7)
- Maks 5 pelaksana per item.
- AHS maks 1000 baris komponen; MATERIAL maks 994 jenis. Dicek sebelum unduhan.
- Item dengan >1 pelaksana: pembagian volume diisi di STAFF; kosong = dibagi rata.

## Verifikasi
Chromium headless (klik UI asli) + LibreOffice recalculation:
- RAP/RAB per item di ADMIN BOBOT PEK = HTML (selisih maks < 1e-5 pada 300 item).
- Grand total RAB UPDATE = RAB klien = HTML.
- STAFF tanpa RAP/margin.
- .gs lolos cek sintaks.

## V2 — Template Excel/Google Sheets (rap-to-rab_V2.html)

Alur: HTML "Unduh template" → isi bersama di Google Sheets/Excel → File > Download .xlsx → "Import" di HTML → "Buat Excel" (STAFF/ADMIN/.gs/RAB klien).

Sheet template:
- RAB: A–G = RAB klien (print area). Kanan = RAP referensi: I kode AHSP, J/K upah/bahan manual, L/M upah/bahan dari AHSP, N RAP/sat, O jumlah RAP, P harga RAB MANUAL (override), Q pelaksana, R margin item, S CEK. H = level (1 seksi, S subtotal, END).
- F = IF(ISNUMBER(P), P, CEILING(ROUND(N*(1+margin),6), step)) → otomatis, bisa override.
- Parameter I2:J6 (margin, step, overhead, digit pembulatan GT, disc); ringkasan L2:N6.
- AHSP: analisa per kode (bisa tambah kode custom, mis. X.10); harga diambil dari HARGA DASAR via key.
- HARGA DASAR: harga komponen (upah/bahan/alat) satu tempat.
- SETUP: tanggal, daftar pelaksana, termin.

Aturan import:
- Yang dibaca input (bukan hasil formula); hasil cache F hanya untuk dibandingkan (toleransi 0,5).
- Angka berupa teks → kosong + peringatan (sama dengan perilaku sheet).
- Kode AHSP sebaiknya format teks (mis. "2.2" bukan angka); kode angka/tanggal → peringatan.
- Baris sisipan tanpa formula tetap terbaca (HTML hitung ulang).
- Item dengan rincian berbeda dari katalog → diekspor sebagai kode baru X.n.

Hasil uji V2:
- Template kosong & terisi direcalc LibreOffice: tanpa error; CEK menandai kode salah & harga kosong.
- Import: semua harga satuan = file; ADMIN = HTML (selisih 0); RAB klien GT = file.
- Round-trip JSON V1 & 300 item: identik.

Batas: maks 5 pelaksana/item, AHS 1000 baris, MATERIAL 994 (warisan V7). Google Sheets tidak diuji langsung; hanya fungsi yang kompatibel Sheets.
