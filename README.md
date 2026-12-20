# Formasi CASN 2026: S-1 Psikologi, S-1 Manajemen, S-2 Manajemen

Data formasi dari [SSCASN BKN](https://sscasn.bkn.go.id/daftar-formasi/), difilter untuk tiga kualifikasi pendidikan:

| Jurusan | Formasi | Total kebutuhan |
|---|---|---|
| S-1 PSIKOLOGI | 373 | 2.740 |
| S-1 MANAJEMEN | 1.469 | 11.877 |
| S-2 MANAJEMEN | 195 | 360 |

Diambil 20 Desember 2026 (semua event: Seleksi CASN Nasional 2026 dan Sekolah Rakyat 2026).

**Lihat online:** https://ryanhutama.github.io/formasi-cpns-2026/

## Isi

- `index.html`: tabel interaktif (filter jurusan, instansi, event, jenis formasi, gaji, kebutuhan; klik baris untuk persyaratan administrasi; unduh CSV hasil filter).
- `formasi_cpns_2026_psikologi_manajemen.xlsx`: Excel, sheet "Semua" + satu sheet per jurusan, AutoFilter aktif.
- `scraper/`: script untuk mengambil ulang data.

Kolom: instansi, jabatan, kualifikasi pendidikan, lokasi penempatan, persyaratan administrasi, estimasi gaji (min–maks), kebutuhan, jenis formasi, usia, butuh STR, uraian tugas.

Pencocokan jurusan persis seperti filter di situs SSCASN (mis. "S-1 PSIKOLOGI UMUM" tidak ikut).

## Update data

```bash
pip install openpyxl
bash scraper/fetch.sh
```

Sumber data: API publik portal SSCASN (`api-rekrutmen.bkn.go.id/portal/api`). Bukan situs resmi BKN; selalu cek ulang di sscasn.bkn.go.id sebelum mendaftar.
