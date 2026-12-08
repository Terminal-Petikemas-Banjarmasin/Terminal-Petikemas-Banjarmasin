---
name: hitung-yor-dwelling-time
description: Hitung YOR (Yard Occupancy Ratio), Dwelling Time, dan lama tumpuk (long stay) petikemas TPK Banjarmasin dari export TOSNOS/Palapa "Container yard blok summary" dan "Terminal in/out", termasuk langkah membuka website TOSNOS dan laporan mana yang harus diexport. Pakai skill ini saat pengguna minta YOR, dwelling time, DT, lama tumpuk, long stay, atau okupansi lapangan dihitung, atau bertanya laporan TOSNOS apa yang harus dibuka untuk itu.
---

# Hitung YOR dan Dwelling Time

Dasar: dokumen "List Reporting Terminal Petikemas" (Pelindo). Laporan yang dipakai:

| Yang dihitung | Buka di TOSNOS/Palapa | Nama di Praya |
|---|---|---|
| **YOR** | **Container yard blok summary** | YOR |
| **Dwelling Time** | **Terminal in/out** | Dwelling Time |
| Lama tumpuk (long stay) | Terminal in/out (petikemas yang belum keluar) | Report Container long stay with tagihan storage |

## Langkah 1: buka website dan export (dilakukan pengguna, atau AI yang punya browser)

1. Buka alamat website TOSNOS/Palapa terminal (`alamat_tosnos` di config; tanyakan ke pengguna
   bila belum ada). **Login dilakukan pengguna sendiri.** Jangan minta, simpan, atau mengetik
   password atas nama pengguna.
2. **YOR**: buka menu laporan (Report/Reporting), pilih **Container yard blok summary**.
   - Terminal: TPK Banjarmasin, semua blok.
   - Waktu: saat ini (YOR saat rapat), atau export beberapa kali dalam periode. Tiap file =
     satu snapshot; rata-ratanya dilaporkan sebagai YOR periode.
   - Export ke **Excel** (.xlsx; .xls dan .csv juga bisa).
3. **Dwelling Time**: buka laporan **Terminal in/out**.
   - Periode: awal s.d. akhir periode yang diminta (mis. 1-31 Desember).
   - Semua kategori (Import, Export, Transhipment), Full dan Empty, semua ukuran.
   - Kolom yang dibutuhkan: nomor petikemas, ukuran, F/E, kategori (atau via masuk/keluar:
     kapal/truk), waktu masuk, waktu keluar.
   - Untuk lama tumpuk, pastikan export juga memuat petikemas yang **belum keluar** (waktu keluar
     kosong), termasuk yang masuk sebelum periode. Kalau tidak bisa, pakai laporan long stay Praya.
   - Export ke **Excel**.
4. Lampirkan file-file itu ke AI. Nama file bebas; jenis laporan dikenali dari judul kolomnya.

Nama menu persis dan alamat website belum dikonfirmasi; yang pasti hanya nama laporannya (dari
List Reporting). Bila menu berbeda, cari laporan dengan nama di tabel di atas.

## Langkah 2: hitung

`<folder-skill>` = folder tempat SKILL.md ini. Butuh Python 3.9+ dan `openpyxl`
(`pip install -r <folder-skill>/requirements.txt`); file .xls butuh `xlrd` juga.

```bash
python3 <folder-skill>/scripts/hitung_yor_dt.py \
  --sumber <file-atau-folder-export> \
  --mulai "YYYY-MM-DD HH:MM" --sampai "YYYY-MM-DD HH:MM" \
  --out HASIL_YOR_DT.xlsx --json-ringkasan ringkasan.json [--config config.json]
```

- Simpan lampiran di folder kerja sementara (repo ini publik: jangan commit export TOSNOS).
- `--mulai/--sampai` = periode Dwelling Time (berdasarkan waktu keluar). Kosong = seluruh data.
- File tidak dikenali / kolom salah: jalankan dengan `--periksa`, lihat nama kolom aslinya, lalu
  isi `"kolom"` di config, mis. `{"inout": {"masuk": "Gate In Time", "keluar": "Gate Out Time"}}`.
  Peran kolom: `yor` = blok, kapasitas, terisi_teu, terisi_box, yor_persen, c20, c40, c45;
  `inout` = no_cont, masuk, keluar, via_masuk, via_keluar, ukuran, fe, kategori.
- Kapasitas blok tidak ada di laporan: isi `"kapasitas_blok": {"1A": 400, ...}` (TEU).
  Blok yang tidak dihitung (mis. reefer/depo): `"blok_dikecualikan"`.

Baca `ringkasan.json` (`teks`, `yor`, `dwelling_time`, `long_stay`, `peringatan`), sampaikan
hasil dan semua peringatan ke pengguna, lalu kirim file Excel hasilnya.

## Rumus

- **YOR blok** = TEU terisi ÷ kapasitas TEU × 100%. **YOR total** = Σ TEU terisi ÷ Σ kapasitas
  (bukan rata-rata persen blok). TEU: 20' = 1, 40'/45' = 2. Bila laporan hanya memberi jumlah
  box per ukuran, TEU dihitung dari situ; bila hanya YOR % dan TEU, kapasitas = TEU ÷ YOR.
  Kolom YOR berbentuk rasio 0-1 dikenali otomatis. Baris TOTAL laporan dipakai untuk cek silang.
- **Dwelling Time** = waktu keluar − waktu masuk (hari, 2 desimal), untuk petikemas yang
  **keluar dalam periode**; rata-rata per box. Dipisah Import/Export/Transhipment × Full/Empty,
  plus median, maksimum, dan sebaran (≤1, 1-3, 3-7, >7 hari). Kategori diambil dari kolom
  kategori; bila tidak ada, dari via: kapal→truk = Import, truk→kapal = Export,
  kapal→kapal = Transhipment. Petikemas yang sama di beberapa file dihitung sekali.
- **Lama tumpuk** = petikemas yang masih di lapangan pada akhir periode dengan umur di atas
  `batas_long_stay_hari` (default 3 hari; ubah sesuai aturan terminal).

## Hasil

`HASIL_YOR_DT.xlsx`: sheet Ringkasan, YOR per Blok, Detail DT (per petikemas), Long Stay.

## Belum pasti (konfirmasi ke pengguna)

- Belum ada contoh export asli "Container yard blok summary" dan "Terminal in/out"; script baru
  diuji dengan data contoh buatan (judul kolom Inggris/Indonesia, header 2 baris, CSV `;`,
  tanggal teks dd-mm-yyyy, YOR persen/rasio). Pada export asli pertama, jalankan `--periksa`
  dan cocokkan hasil dengan angka YOR/DT di Praya.
- Alamat website dan urutan menu TOSNOS.
- Batas long stay dan masa bebas storage ("Masa 1.1 dan 1.2 nol rupiah") belum dihitung sebagai
  tagihan.
- Bila satu blok muncul di beberapa baris (mis. per ukuran), kapasitasnya ikut dijumlahkan; cek
  bentuk laporan aslinya.
