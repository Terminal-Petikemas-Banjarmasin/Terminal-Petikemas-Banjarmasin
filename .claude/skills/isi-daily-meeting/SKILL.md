---
name: isi-daily-meeting
description: Isi otomatis notulen Excel "DAILY MEETING Terminal Petikemas Banjarmasin" (FORMAT_DAILY_MEETING_EXCEL.xlsx) dari export TOS/TOSNOS - PDF/Excel Vessel Voyage, PDF Manning & Deployment, dan Vessel Operation Report. Pakai skill ini saat pengguna melampirkan format daily meeting, atau minta notulen/daily meeting/rapat harian operasional diisi, dibuat, atau di-generate.
---

# Isi Daily Meeting

Format daily meeting berisi satu sheet bernama `TGL ddmmyyyy JAM HH.MM`: tanggal/jam, kapal per
berth + BSH WORKING, daftar peserta dan dokumen (checkbox), lalu DISCUSSION dan CONCLUSIONS.

## Sumber data

Jenis file dikenali dari isinya; urutan dan nama file bebas. Semua opsional, tetapi makin
lengkap makin banyak yang terisi.

| Sumber (TOSNOS/Palapa) | Dipakai untuk |
|---|---|
| **Vessel Voyage** (Excel TOSNOS diutamakan, atau PDF; boleh banyak) | Dasar nama berth (kolom Berth) dan pembagian kapal menurut **Calling Status** (aturan pengguna): **Working = Kapal During** (mengisi 3 baris BERTH di atas, lihat di bawah), **Departure dengan ATD dalam 24 jam sebelum rapat = Kapal Sebelumnya**, **Planned dalam 24 jam = Kapal Sandar/selanjutnya** (Arrival = sudah tiba menunggu sandar, ikut dimasukkan; yang ETB-nya sudah lewat tetapi belum sandar tetap masuk selama belum lewat 24 jam). Status di file adalah status saat diexport; untuk rapat sebelum waktu export (uji tanggal lalu) status diturunkan dari ATB/ATD aktual (Departure yang ATB-nya setelah rapat = Planned, dst.). Kolom Bongkar/Muat (Box) di Excel dipakai untuk B/M dan BSH kapal sebelumnya bila Operation Report tidak ada: (bongkar+muat)/jam ATB-ATD = GBP (MERATUS CILEGON 579/21,08 = 27,46, sama dengan Operation Report). "Voyage Canceled" dibuang. Waktu export dibaca dari metadata PDF/Excel (Excel: dcterms:created UTC -> WITA +8); lebih dari 6 jam sebelum rapat -> peringatan. Kapal Planned dicek langsung di TOSNOS (keputusan pengguna): bila export tidak memuat satu pun kapal Planned/Arrival -> peringatan, minta pengguna export ulang Vessel Voyage dari TOSNOS dengan status Planned. |
| **Manning & Deployment** (PDF, boleh banyak) | dipilih shift yang memuat jam rapat (atau shift terakhir sebelumnya). Shift yang selesai lebih dari 24 jam sebelum rapat TIDAK dipakai (breakdown hari lain menyesatkan); bagian Manning dibiarkan kosong dengan peringatan. Manning Deployment (group/shift, personel on duty, alat beroperasi, breakdown, cuti/standby), BIMA (Ketidaksiapan Alat yang teknisinya BIMA), Equipment Breakdown, sisa/realisasi B/M kapal during. |
| **Vessel Operation Report** (.xlsx, satu per kapal, boleh banyak) | **BSH = GBP** TOS (box per jam berthing, keputusan terakhir pengguna), B/M, hambatan terbesar. Dicocokkan ke Vessel Voyage lewat kode voyage TOS (mis. MGON-0002). |
| config JSON (`config.contoh.json`) | pemimpin rapat, lokasi, isian manual, checkbox dokumen |

Pemetaan ke daftar Reporting TOSNOS (List Reporting Terminal Petikemas): BCH/BSH/ET-BT dan
Summary per Kapal → Vessel periodic report / Vessel productivity list; IDLE/NOT → QCC STOPPAGE
(sudah ada di Vessel Operation Report); YOR → Container yard blok summary (belum didukung, isi
manual lewat config).

## Langkah

`<folder-skill>` = folder tempat SKILL.md ini (di repo: `.claude/skills/isi-daily-meeting`).
Butuh Python 3.9+ dengan `openpyxl` dan `pypdf` (`pip install -r <folder-skill>/requirements.txt`);
tidak butuh lxml, pdftotext, atau LibreOffice.

1. Simpan lampiran di folder kerja sementara (jangan commit ke repo publik; `.gitignore` menolak
   xlsx/pdf). Jalankan script dari folder lain, bukan dari folder lampiran.
2. Jalankan:

   ```bash
   python3 <folder-skill>/scripts/isi_daily_meeting.py \
     --template <FORMAT_DAILY_MEETING_EXCEL.xlsx> \
     --sumber <vessel_voyage.xlsx|pdf> <manning*.pdf> <operation_report*.xlsx> \
     --waktu "YYYY-MM-DD HH:MM" --out <folder-hasil>/ \
     [--config config.json] [--json-ringkasan ringkasan.json]
   ```

   `--sumber` boleh berisi folder. Nama hasil: `DAILY_MEETING_TGL_ddmmyyyy_JAM_HH.MM.xlsx`.
   Modul pendukung (`isi_laporan.py`, `xlsx_xml.py`, `macro_sim.py`) dicari di folder `scripts`
   yang sama; di repo diambil dari skill `isi-laporan-kinerja-kapal/scripts`.
3. Baca JSON ringkasan: `teks` (isi tiap baris discussion/conclusions), `berth`, `dokumen`,
   `manning_dipakai`, dan `peringatan`. Sampaikan peringatan ke pengguna, terutama Operation
   Report kapal yang belum dilampirkan dan isian yang tidak punya sumber di TOS.
4. Tanyakan isian manual yang kosong (HSSE, Yard Planning, Yard Critical, Solusi Yard/
   Operasional/Teknis, Meeting Leader). Jangan mengarang. Jalankan ulang dengan config
   `"isian"` bila pengguna memberikannya.
5. Kirim file Excel hasil ke pengguna.

## Yang diisi

- Nama sheet `TGL ddmmyyyy JAM HH.MM` (print area ikut diganti), C4 `dd-mm-yyyy/HH.MM`, C5 lokasi
  (config), C6 pemimpin rapat (config).
- Baris BERTH (C8:C10) adalah 3 slot kapal yang sandar saat rapat, **bukan berth tetap 1/3/4**
  (pengguna: "sesuaikan saja, jangan dipatok"). Data TOS Nov-Des 2026 tidak pernah lebih dari 3
  kapal sandar bersamaan, dengan kode berth apa saja (B1-B4, kadang dua kapal di B3). Kapal
  diurutkan menurut berth lalu ATB; C = `BERTH n` sesuai kolom Berth Vessel Voyage, D = `NAMA
  V.voyage`, E = `BSH WORKING  x` (GBP Operation Report kapal itu; `-` jika belum ada). Slot sisa
  diisi berth kosong (diutamakan label asli format) dengan `-`. Lebih dari 3 kapal: baris terakhir
  digabung dengan ` / ` dan muncul peringatan. Nomor BERTH 01/02/03 di PDF Manning adalah urutan
  slot, bukan kode berth, jadi tidak dipakai untuk label.
- Checkbox dokumen F13:F23 (checkbox sel Excel, nilai TRUE/FALSE): otomatis TRUE untuk Berth
  Allocation Map (ada Vessel Voyage), Manning & Deployment, Kesiapan Alat, Kesiapan Alat PT BIMA
  (ada Manning), Notulen. Lainnya lewat `"dokumen"` di config.
- DISCUSSION dan CONCLUSIONS: teks ditulis di sel label yang sama (`HSSE: ...`), tinggi baris
  disesuaikan panjang teks. Label dicari di bawah judul DISCUSSION/CONCLUSIONS, jadi label
  peserta yang namanya sama (Yard Planning) tidak tertimpa.
- Kendala Utama: alasan IDLE terbesar (jam crane) dari Operation Report kapal sebelumnya dan
  during, beserta remark. Rest/NOT tidak dihitung sebagai kendala.
- `"isian"` di config menimpa teks otomatis; `{"tambah": "..."}` menambahkan di belakangnya.

## Keputusan pengguna

- BSH di semua bagian (BSH WORKING, kapal sebelumnya/during, Produktivitas) = GBP Operation
  Report (box ÷ jam berthing). Pengguna sempat memilih NBP, lalu menetapkan GBP. Config
  `"bsh_dari": "NBP"` hanya bila pengguna memintanya.
- Kapal Sebelumnya = kapal yang ATD-nya dalam 24 jam sebelum rapat (`jam_ke_belakang`).

## Belum pasti (konfirmasi ke pengguna)

- Belum ada contoh notulen yang sudah terisi; gaya kalimat discussion masih dugaan.
- Sumber YOR (Container yard blok summary) dan HSSE belum ada contoh export-nya.
- Kapan checkbox dokumen dicentang.

## Catatan teknis

- Ditulis langsung ke XML (`xlsx_xml.py`) tanpa lxml, sehingga checkbox sel Excel
  (`featurePropertyBag`), logo, dan format tetap utuh.
- PDF tanpa pdftotext (Windows): Vessel Voyage dengan pypdf layout, Manning dengan
  `chars_layout`; kedua hasil sudah diuji sama dengan pdftotext (100 kapal Vessel Voyage dan
  seluruh isi Manning contoh). Status Vessel Voyage yang terpecah dua baris ("Voyage /
  Canceled") dirakit ulang.
