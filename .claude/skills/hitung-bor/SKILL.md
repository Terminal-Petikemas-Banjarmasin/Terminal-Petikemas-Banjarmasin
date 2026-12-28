---
name: hitung-bor
description: Hitung BOR (Berth Occupancy Ratio) dermaga TPK Banjarmasin dari export Vessel Voyage TOSNOS - BOR periode, harian, mingguan, rata-rata kapal di dermaga, dan peringatan dini bila BOR mingguan >= 45% atau rata-rata kapal >= 2,4. Rumus Laporan BOR BTP (LOA + 5 m) x jam sandar / (600 m x 24 jam x hari), sama dengan website Kinerja Terminal. Termasuk langkah membuka TOSNOS dan export yang dibutuhkan. Pakai skill ini saat pengguna minta BOR, okupansi dermaga, atau kepadatan dermaga dihitung atau dipantau.
---

# Hitung BOR

Di List Reporting Terminal Petikemas, BOR ada di Praya ("BOR") tetapi **tidak ada laporannya di
Palapa/TOSNOS**. Karena itu BOR dihitung dari export **Vessel Voyage** TOSNOS. Rumus sama dengan
website Kinerja Terminal Banjarmasin (fungsi `borPct()` di `index.html`) dan Laporan BOR BTP.

## Langkah 1: export dari TOSNOS (pengguna, atau AI yang punya browser)

1. Buka website TOSNOS/Palapa (`alamat_tosnos` di config; tanyakan bila belum ada). **Login
   dilakukan pengguna sendiri**; jangan minta, simpan, atau mengetik password.
2. Buka laporan **Vessel Voyage**.
   - Periode: mulai **beberapa hari sebelum** awal periode BOR (agar kapal yang sudah sandar
     sebelum tanggal 1 ikut), sampai akhir periode.
   - Semua status (Departure, Working, Planned). Planned tidak dihitung, tetapi tidak apa-apa ikut.
   - Export ke **Excel**. Kolom yang dipakai: Voyage, Vessel Name, ATB, ATD, Calling Status, Berth
     (LOA bila ada).
3. Lampirkan file ke AI. Boleh beberapa file (mis. per bulan); kapal yang sama dihitung sekali.

## Langkah 2: hitung

`<folder-skill>` = folder tempat SKILL.md ini. Butuh Python 3.9+ dan `openpyxl`
(`pip install -r <folder-skill>/requirements.txt`). Mesin hitung `hitung_yor_dt.py` dicari di
folder `scripts` yang sama; di repo diambil dari skill `hitung-yor-dwelling-time` (LOA di
`hitung-yor-dwelling-time/data/loa_kapal.json`), jadi angka BOR kedua skill selalu sama.

```bash
python3 <folder-skill>/scripts/hitung_bor.py \
  --sumber <vessel_voyage.xlsx atau folder> \
  --mulai "YYYY-MM-DD HH:MM" --sampai "YYYY-MM-DD HH:MM" \
  --out HASIL_BOR.xlsx --json-ringkasan ringkasan.json [--config config.json]
```

- Simpan lampiran di folder kerja sementara (repo ini publik: jangan commit export TOSNOS).
- Tanpa `--mulai`: mulai 00:00 setelah ATB paling awal di file. `--sampai` dipotong ke waktu
  export file (hari terakhir yang belum lengkap ditandai), karena kapal Working dihitung sampai
  jam export; ETD-nya belum pasti.
- File tidak terbaca: `--periksa`, lalu isi `"kolom": {"voyage": {"atb": "<nama kolom>", ...}}`.

Baca `ringkasan.json` (`bor`, `rata2_kapal_sandar`, `harian`, `mingguan`, `peringatan`, `teks`),
sampaikan hasil, minggu berstatus WASPADA, dan semua peringatan, lalu kirim file Excel.

## Rumus

- **BOR** = Σ (LOA + 5 m) × jam sandar dalam periode ÷ (panjang dermaga 600 m × 24 jam × jumlah
  hari) × 100%. Jam sandar = ATB s.d. ATD (Departure) atau s.d. waktu export (Working), dipotong
  ke periode. Planned, Arrival, dan Canceled tidak dihitung.
- **LOA**: kolom LOA di export bila ada → `loa_kapal.json` (133 kapal dari data website) →
  `"loa_kapal"` di config → 106 m dengan peringatan (default yang sama dengan website).
- **Rata-rata kapal di dermaga** = Σ jam sandar ÷ jam periode.
- **Harian** per tanggal 00:00-24:00; **mingguan** Senin-Minggu, dipotong ke periode.
- **WASPADA** bila BOR mingguan ≥ 45% atau rata-rata kapal ≥ 2,4. Ambang dari analisis di website
  Kinerja Terminal (minggu-minggu 2026): sampai ~2,4 kapal (80% dari 3 tambatan, BOR mingguan ~45%)
  waiting time 18-21 jam, di atasnya hampir dua kali lipat (~38 jam). Jadi percepatan
  (tambah truk, operator pengganti saat istirahat, tunda pekerjaan yard yang bentrok) dijalankan
  sebelum antrean terbentuk. Ubah lewat `ambang_bor_mingguan` / `ambang_kapal_sandar`.
- Config lain: `panjang_dermaga_m` (600), `jarak_aman_m` (5), `loa_default_m` (106).

## Hasil

`HASIL_BOR.xlsx`: Ringkasan (BOR periode, rumus, tabel mingguan + status), Harian, Per Kapal.

Contoh dari Vessel Voyage asli 1-4 Desember 2026: BOR 50,46% (51,93 / 48,60 / 49,01 / 52,29%
per hari), rata-rata 2,66 kapal; 1 Desember dicek manual sama.

## Belum pasti (konfirmasi ke pengguna)

- Pengguna menyebut chat Claude "rumus excel BOR YOR" sebagai referensi; chat itu tidak bisa
  dibuka dari sesi Claude Code. Rumus diambil dari website di repo; bila rumus di chat/Excel
  berbeda (panjang dermaga, jarak aman, cara hitung kapal Working), minta pengguna menempelkannya.
- Belum dibandingkan dengan angka BOR Praya / form input untuk bulan yang sama.
- BOR per tambatan (B1-B4) belum dihitung karena panjang tiap tambatan belum diketahui.
