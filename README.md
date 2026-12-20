# Formasi CASN 2026: Semua Nama Pendidikan

Seluruh data formasi dari [SSCASN BKN](https://sscasn.bkn.go.id/daftar-formasi/), bisa difilter berdasarkan nama pendidikan.

- **30.695 formasi**, total kebutuhan **151.465**, dari **24 instansi**
- **4.467 nama pendidikan** unik
- Semua event: Seleksi CASN Nasional 2026, Sekolah Rakyat 2026, Guru Agama Sekolah Rakyat 2026
- Diambil 20 Desember 2026

**Lihat online:** https://ryanhutama.github.io/formasi-cpns-2026/

Link langsung dengan filter:
- [S-1 Psikologi + S-1 Manajemen + S-2 Manajemen](https://ryanhutama.github.io/formasi-cpns-2026/#pend=S-1%20PSIKOLOGI|S-1%20MANAJEMEN|S-2%20MANAJEMEN)
- Format umum: `.../#pend=NAMA%20PENDIDIKAN|NAMA%20LAIN`

## Isi

| File | Isi |
|---|---|
| `index.html` | Tabel interaktif. Tab **Formasi**: dropdown nama pendidikan (centang, bisa lebih dari satu, ada kotak cari), jenjang, instansi, event, jenis formasi, gaji, kebutuhan, pencarian teks; filter per kolom di bawah judul tabel (koma = atau, spasi = dan); klik baris untuk persyaratan administrasi; unduh CSV hasil filter. Tab **Daftar Nama Pendidikan**: semua nama pendidikan beserta jumlah formasi, kebutuhan, dan instansi; klik untuk melihat formasinya. |
| `formasi_cpns_2026_semua.xlsx` | Sheet "Daftar Nama Pendidikan" + sheet "Semua Formasi" (30.695 baris), AutoFilter aktif. |
| `formasi_cpns_2026_psikologi_manajemen.xlsx` | Khusus S-1 Psikologi, S-1 Manajemen, S-2 Manajemen (1 sheet per jurusan). |
| `daftar_nama_pendidikan.csv` | Daftar 4.467 nama pendidikan + jenjang, jumlah formasi, kebutuhan, instansi. |
| `scraper/` | Script untuk mengambil ulang data. |

Kolom formasi: instansi, jabatan, kualifikasi pendidikan, lokasi penempatan, persyaratan administrasi, estimasi gaji (min–maks), kebutuhan, jenis formasi, usia, butuh STR, uraian tugas.

Pencocokan nama pendidikan persis seperti filter di situs SSCASN (mis. memilih "S-1 PSIKOLOGI" tidak ikut menampilkan "S-1 PSIKOLOGI UMUM"; pilih keduanya jika perlu). Jenjang diturunkan dari awalan nama (S-1, S-2, D-III, Profesi, dst.).

## Update data

```bash
pip install openpyxl
bash scraper/fetch.sh
git add -A && git commit -m "Update data" && git push
```

Sumber data: API publik portal SSCASN (`api-rekrutmen.bkn.go.id/portal/api`). Bukan situs resmi BKN; selalu cek ulang di sscasn.bkn.go.id sebelum mendaftar.
