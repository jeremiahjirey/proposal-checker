# PKM Proposal Format Checker

Script Python untuk memastikan format proposal Program Kreativitas
Mahasiswa (PKM) sesuai aturan penulisan, sebelum proposal diunggah.
Bisa mengecek file **`.docx`** yang masih ditulis dan **PDF final**
yang siap unggah, dalam satu script: `checker.py`.

Aturan yang dipakai berasal dari slide "Format Penulisan Proposal"
(transkripsi lengkapnya ada di `breakdown.md`).

## Aturan yang dicek

| Aspek | Aturan |
|---|---|
| Huruf | Times New Roman ukuran 12, termasuk nomor halaman |
| Spasi dan perataan | Jarak baris 1,15 spasi, rata kiri dan kanan |
| Kertas dan kolom | Ukuran A4, satu kolom |
| Margin | Kiri 4 cm; kanan, atas, dan bawah masing-masing 3 cm |
| Bagian inti | Pendahuluan sampai Daftar Pustaka **maksimum 10 halaman untuk semua bidang PKM, kecuali PKM-GFT** |
| PKM-GFT | Bagian inti diperbolehkan **8-15 halaman** (maksimum 15) |
| Judul | Maksimum 20 kata, huruf kapital, Bahasa Indonesia |
| Penomoran | Daftar isi huruf romawi di kanan bawah; bagian inti dan lampiran angka arab di kanan atas, mulai dari 1 di Pendahuluan |
| Berkas | PDF maksimum 5 MB, pola nama `namaketua_namaPT_PKMxx.pdf` |
| Struktur | Daftar Isi → Bab 1 Pendahuluan → … → Daftar Pustaka → Lampiran |
| Lainnya | Tidak ada halaman sampul dan halaman pengesahan di dalam file; perujukan pustaka memakai Harvard style (nama belakang, tahun, urut alfabetis) |

Perbedaan cek `.docx` dan PDF:

- **`.docx`** — margin, kolom, font (termasuk header/footer nomor
  halaman), spasi, perataan, struktur, urutan alfabetis daftar
  pustaka, dan default dokumen. Jumlah halaman hanya peringatan dari
  metadata, karena halaman pasti baru terlihat setelah rendering.
- **PDF final** — semua di atas dari posisi teks asli, ditambah
  ukuran berkas, pola nama berkas, jumlah halaman inti yang pasti,
  dan penomoran halaman (romawi/arab, posisi, dan urutannya).

## Syarat

- Python 3.10 atau lebih baru
- Paket `python-docx` dan `pymupdf`

## Instalasi

Jalankan sekali saja:

```bash
pip install python-docx pymupdf
```

Di Windows, bila perintah `pip` tidak dikenali:

```powershell
py -m pip install python-docx pymupdf
```

## Cara menjalankan

Simpan `checker.py` di folder yang sama dengan file proposal, lalu
buka terminal di folder tersebut.

Cek file Word yang masih ditulis:

```bash
python checker.py proposal.docx
```

Cek PDF final sebelum unggah:

```bash
python checker.py Budi_UniversitasContoh_PKMKC.pdf
```

Sekalian cek judul (maksimum 20 kata, seluruhnya huruf kapital):

```bash
python checker.py Budi_UniversitasContoh_PKMKC.pdf --judul "JUDUL PKM KAMU DI SINI"
```

Bila nama berkas belum mengikuti pola, sebutkan kode skemanya manual.
Ini penting untuk batas halaman inti, terutama PKM-GFT:

```bash
python checker.py proposal.pdf --skema GFT
python checker.py proposal.docx --skema KC
```

Laporan dalam format JSON (untuk diolah program lain):

```bash
python checker.py proposal.pdf --json
```

Di Windows, ganti `python` dengan `py` bila `python` tidak dikenali.
Di Linux/macOS bisa juga memakai `python3`.

Kode skema yang dikenal: `RE`, `RSH`, `K`, `PM`, `PI`, `KC`, `KI`,
`GFT`, `VGK`, `AI`. Pada nama berkas, kode skema boleh ditulis
dengan atau tanpa tanda hubung, misalnya `PKMKC` dan `PKM-KC`.

## Membaca hasil

Setiap temuan diberi label:

- `[INFO]` — keterangan, misalnya ukuran PDF, total halaman, dan
  jumlah halaman inti yang terdeteksi.
- `[PERINGATAN]` — perlu ditinjau. Contoh: default dokumen masih
  Calibri 11, font Liberation Serif (pengganti Times New Roman dari
  LibreOffice), atau hasil cek heuristik.
- `[GAGAL]` — wajib diperbaiki sebelum unggah. Contoh: margin salah,
  font bukan Times New Roman 12, penomoran salah posisi/urutan,
  halaman inti melewati batas, atau nama berkas tidak sesuai pola.

Di akhir laporan ada ringkasan, misalnya:

```text
Ringkasan: 0 GAGAL, 3 PERINGATAN.
```

Target sebelum unggah: **0 GAGAL**, dan semua peringatan sudah
dipahami penyebabnya.

Kode keluar (exit code) script: `0` bila tidak ada GAGAL, `1` bila
ada GAGAL, `2` bila file tidak ditemukan/tidak valid/dependency
belum terpasang.

## Mengubah aturan

Semua angka aturan ada di bagian `CONFIG` di atas `checker.py`:
ukuran kertas, margin, font, spasi, batas kata judul, batas halaman
inti (umum dan PKM-GFT), batas ukuran PDF, dan daftar kode skema.
Ubah di sana bila pedoman kampus atau tahun berjalan berbeda.

## Batasan dan asumsi

- Spasi, perataan justify, dan Harvard style pada PDF dicek secara
  heuristik dari posisi teks, jadi hasilnya PERINGATAN, bukan GAGAL.
- Judul berbahasa Indonesia tidak dicek otomatis; periksa manual.
- `xx` pada pola nama `namaketua_namaPT_PKMxx.pdf` diasumsikan kode
  skema PKM. "Huruf kapital" pada judul diasumsikan seluruh judul
  huruf besar.
- Font Liberation Serif dilaporkan sebagai PERINGATAN, bukan GAGAL,
  karena itu pengganti Times New Roman dari LibreOffice. Untuk PDF
  final, sebaiknya ekspor dari aplikasi yang benar-benar memakai
  Times New Roman.
- PDF hasil scan (tidak ada teks yang bisa dibaca) tidak bisa
  diverifikasi formatnya.
- Checker hanya membaca file; isi proposal tidak diubah.

## Contoh hasil uji

Template `Template_PKM-KC_2026.docx` diuji pada 2026-12-24:
**0 GAGAL, 3 PERINGATAN** — default dokumen Calibri 11 pt, contoh
daftar pustaka template belum urut alfabetis, dan metadata halaman
`.docx` tidak akurat. Detailnya ada di
`hasil-uji-template-pkm-kc.md`.

Batas halaman inti juga diuji pada 8 kombinasi: bidang selain GFT
lolos di 10 halaman dan gagal di 11; PKM-GFT gagal di 7, lolos di 8
dan 15, gagal di 16 halaman.

## Berkas dalam folder ini

| Berkas | Isi |
|---|---|
| `checker.py` | Script checker (`.docx` dan PDF final) |
| `breakdown.md` | Transkripsi aturan dari foto slide, pemetaan ke checker, dan klarifikasi aturan |
| `hasil-uji-template-pkm-kc.md` | Laporan uji template PKM-KC 2026 |
| `README.md` | Dokumen ini |

## Pemecahan masalah

- **`pip`/`python` tidak dikenali** — di Windows gunakan `py` dan
  `py -m pip ...`; pastikan Python terpasang dan opsi "Add Python to
  PATH" dicentang saat instalasi.
- **"Modul pymupdf belum terpasang"** — jalankan
  `pip install pymupdf`, lalu ulangi perintah checker.
- **Nama berkas GAGAL padahal merasa sudah benar** — pola yang
  diterima adalah `namaketua_namaPT_PKMxx.pdf` tanpa spasi dan tanpa
  garis bawah tambahan di nama ketua/PT; atau gunakan `--skema` untuk
  menyebut skema secara manual saat masih tahap draf.
- **Banyak PERINGATAN Liberation Serif** — PDF diekspor dari
  LibreOffice tanpa Times New Roman terpasang. Pasang font Times New
  Roman atau ekspor dari Microsoft Word untuk PDF final.
- **Peringatan default dokumen Calibri 11** — ubah style Normal /
  default dokumen menjadi Times New Roman 12 sebelum mengisi
  proposal, agar teks baru, daftar isi otomatis, dan nomor halaman
  tidak mewarisi Calibri 11.
