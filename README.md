# MPP Mission Control

Dashboard MPP dalam **satu file** (`app.py`). Semua data berasal dari file Excel/CSV yang diunggah.
**Tidak ada data yang disimpan** ke disk atau server: file dibaca ke memori sesi dan hilang saat sesi ditutup.

## Struktur
```
mpp_mission_control/
├── app.py                  seluruh kode
├── requirements.txt
├── README.md
├── logo.png                (opsional) logo perusahaan
└── .streamlit/config.toml  tema terang/gelap (ikut pengaturan OS) dan opsi server
```

## Menjalankan
```bash
pip install -r requirements.txt
streamlit run app.py
```

## Peta isi app.py (cari banner `=====`)
1. Konstanta dan utilitas
2. Pembaca Excel / CSV: `load_mpp_excel()` (header otomatis, alias kolom, format bulan, kode sel)
3. Mesin data: `Model` (baseline + log perubahan), `make_events()`
4. UI: tema CSS, sesi (`db`), tabel HTML, grafik SVG (jembatan, tren, timeline)
5. Halaman: Ringkasan, Analisis, Analitik, Update MPP, Register MPP, Additional, Struktur vs MPP, Pergerakan, Kualitas Data, Ekspor, Diskusi
6. Main: halaman unggah, header, navigasi, pengaturan

## Logo perusahaan
Taruh file logo dengan nama **`logo.png`** (juga bisa `.jpg`, `.jpeg`, `.webp`, `.svg`) di folder yang sama dengan `app.py`
(atau di folder `assets/`), lalu jalankan ulang. Logo otomatis tampil di header, halaman unggah, dan ikon tab browser.
Tinggi logo di header 40 px; di mode gelap logo diberi alas putih agar tetap terbaca. Tanpa file logo, tampilan tetap seperti semula.

## Pembacaan file yang fleksibel
- Sheet dipilih otomatis (yang paling cocok); bisa diganti di Pengaturan.
- Baris header dicari otomatis (boleh bergeser); nama kolom dikenali lewat alias (`mpp_id`, `Jabatan`, `Nama`, `Level`, dst.).
- Kolom wajib hanya `Position` dan salah satu dari `MPP Id` / `No`. Kolom lain opsional (muncul peringatan).
- Kolom bulan boleh tanggal, teks (`Dec-26`, `Des 2026`, `2026-12`, `12/2026`) atau serial Excel.
- Kode sel dinormalkan (huruf besar/kecil, spasi). Kode baru dapat diberi arti di Pengaturan > Arti kode di sel bulan.
- Kode `MDA` dibaca OB bila Date of Join sebelum batas (default 1 Nov 2026), selain itu CJ; batas bisa diubah.
- Baris total/kosong dilewati; MPP Id ganda diberi akhiran `-dupN`; file `.csv` juga didukung.

## Struktur organisasi (draw.io)
Unggah file `.drawio` atau `.xml` di halaman awal (opsional) atau lewat Pengaturan > Struktur organisasi (draw.io).
- Dibaca: file terkompresi maupun tidak, banyak halaman (bisa dipilih), judul direktorat dari kontainer/swimlane.
- Pola kotak: satu **unit** = kotak jabatan (judul) dengan **satu atau banyak kotak nama yang bertumpuk menempel di bawahnya**. Tiap kotak nama = satu kursi.
  Kotak nama kosong atau bertuliskan Vacant = vacant; "To be confirmed" = TBC; nama dengan (CJ) = Confirmed Join; (Secondment) / External = secondment.
  Kotak satu sel dengan beberapa baris (jabatan lalu nama) juga tetap dikenali.
- Vacant 2026 / 2027 dibedakan lewat legenda warna di diagram (kotak legenda berisi nama status); tanpa legenda, vacant dibaca Vacant 2026. Arti warna bisa diatur di Pengaturan.
- **Atasan langsung** dibaca dari garis penghubung antar unit (garis tersambung maupun garis bebas, lewat titik temu). Unit yang lebih atas dianggap atasan; nama atasan = nama pertama yang Existing di unit atas.
  Terlihat di profil (Analisis) dan detail posisi (Register MPP).
- Halaman Struktur vs MPP punya **Ringkasan isi struktur**: jumlah Existing, Vacant (2026/2027), TBC, CJ, secondment, dan total kursi, per direktorat lengkap dengan baris Total.
- Kotak dipetakan otomatis ke MPP Id (lewat nama karyawan, lalu judul posisi di direktorat yang sama). Hasilnya usulan; bisa dikoreksi per baris dengan "Ganti MPP Id".
- Mengaktifkan: Struktur vs MPP (peta, keselarasan, To Be Confirmed, Confirmed Join, orang di struktur dengan MPP Non Active, kotak tanpa MPP Id), ringkasan struktur di Ringkasan, dan kotak struktur di profil.
- Tanpa file draw.io, halaman Struktur vs MPP tampil "under maintenance".

## Masih under maintenance (butuh data lain)
Pemeriksaan Portal di Kualitas Data, status Portal, dan atasan langsung (butuh export Portal / data atasan).

## Catatan kerja
Perubahan MPP, usulan, dan diskusi hanya hidup di sesi. Menu **Ekspor** menyediakan unduh dan muat *catatan kerja (JSON)*.

## Analisis AI (opsional)
Tab Usulan di Update MPP dapat memakai Claude bila `ANTHROPIC_API_KEY` diisi (`ANTHROPIC_MODEL` opsional).