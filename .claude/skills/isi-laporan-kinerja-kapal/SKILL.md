---
name: isi-laporan-kinerja-kapal
description: Isi otomatis template Excel "Laporan Kinerja Kapal" (.xlsm, TPK Banjarmasin) dari export TOS (Vessel Operation Report dan Vessel Working List), ditambah PDF Vessel Voyage untuk ATA dan PDF Manning & Deployment untuk alat lapangan. Pakai skill ini saat pengguna melampirkan template laporan kinerja kapal (dd-mm-yy_Laporan_Kinerja_Kapal_...xlsm) bersama file export TOS (.xlsx), atau minta laporan kinerja kapal/voyage diisi, dibuat, atau di-generate.
---

# Isi Laporan Kinerja Kapal

Skill ini mengisi template `.xlsm` dengan data dari dua export TOS:

| Sumber | Cara mengenali | Isinya |
|---|---|---|
| **Vessel Operation Report** | sheet `Page 1`, judul "Vessel Operation Report" | nama kapal dan kode voyage, Berthing, Work Start/End, Departure, Crane Productivity, QC Stoppage, Vessel Stoppage |
| **Vessel Working List** | kolom `PlanType`, `ISO`, `Act. QC`, `Complete Date` | satu baris per container (DS = bongkar, LD = muat) |
| **Vessel Voyage** (PDF atau export Excel) | teks "VESSEL VOYAGE" / kolom `OPR. Voyage` | baris kode voyage TOS (mis. `MGON-0002`): **voyage** dari kolom OPR. Voyage, **ATA** dari kolom ATA(ETA) |
| **Manning & Deployment** (PDF, opsional, **boleh banyak file**) | teks "MANNING & DEPLOYMENT" | alat lapangan dari blok BERTH yang memuat kapal: RTG (beserta yang breakdown), HT, SL, RS, E-RTG. Dari banyak PDF (per shift), dipakai shift yang memuat kapal dan beririsan dengan ATB-ATD (`pilih_manning`); alatnya digabung: alat yang beroperasi di shift mana pun dihitung, breakdown hanya jika tidak pernah beroperasi, HT digabung urut kemunculan. Shift di luar ATB-ATD dilewati dengan peringatan. |

Script mengenali kedua file dari isinya, jadi urutan dan nama file bebas.

## Langkah

1. Simpan setiap file lampiran di folder kerja (scratchpad), jangan di repo, karena repo ini publik.
2. Jalankan:

   ```bash
   python3 -I .claude/skills/isi-laporan-kinerja-kapal/scripts/isi_laporan.py \
     --template <template.xlsm> \
     --sumber <file1.xlsx> <file2.xlsx> [vessel_voyage.pdf] [manning.pdf] \
     --out <folder-hasil>/ \
     [--ata "YYYY-MM-DD HH:MM"] [--voyage "BJ596S"] [--shipping-line "..."] \
     [--config config.json] [--json-ringkasan ringkasan.json]
   ```

   Kalau `--out` berupa folder, nama file dibuat otomatis:
   `dd-mm-yy_Laporan_Kinerja_Kapal_<NAMA_KAPAL>_Voyage_<voyage in>_.xlsm` (tanggal dari ATD), mis. `01-12-26_Laporan_Kinerja_Kapal_MERATUS_CILEGON_Voyage_BJ596S_.xlsm`.
   **Banyak kapal sekaligus**: pakai `scripts/proses_banyak.py --template <template.xlsm> --sumber <file/folder...> --out <folder-hasil>/ [--json-ringkasan semua.json]`. Operation Report dan Working List dipasangkan lewat kode voyage TOS (judul Operation Report vs kolom `Carrier` Working List); Vessel Voyage dan Manning dipakai bersama. Tiap kapal dijalankan terpisah; kapal yang pasangannya tidak lengkap dilaporkan GAGAL tanpa menghentikan yang lain.
3. Baca JSON ringkasan yang dicetak script, terutama `peringatan`. Laporkan ke pengguna:
   - angka utama: B/M, TEUs, crane beserta jam kerjanya, jumlah baris NOT/IDLE;
   - setiap peringatan beserta artinya;
   - data yang tidak ada di export TOS dan harus diisi manual (lihat tabel di bawah).
4. Periksa draf analisis `analisis_DK8`. Kalau kurang enak dibaca, tulis ulang dengan gaya contoh di bawah, lalu jalankan ulang script dengan `--analisis "<teks>"`.
5. Kirim file hasil ke pengguna. Performance_Crane sudah terisi (tiruan macro MULAI2), jadi pengguna **tidak perlu mengklik tombol MULAI atau mengaktifkan macro**. Excel menghitung ulang semua rumus otomatis saat file dibuka. Kalau `performance_crane.dijalankan` bernilai false, sampaikan pesan validasinya (sama dengan pesan MsgBox macro).

## Yang diisi script

**Input Data**
- D3 nama kapal; D4 shipping line dari kode OPR terbanyak di Working List, lewat tabel bawaan `OPERATOR_KE_AGEN` di `isi_laporan.py` (bisa ditambah/ditimpa `operator_ke_agen` di config):

  | OPR | Shipping line (Master agen) |
  |---|---|
  | MRT | MERATUS LINE, PT |
  | SPL | SALAM PACIFIC INDONESIA LINES, PT |
  | TNT | TANTO INTIM LINE, PT |
  | ICL | INDO CONTAINER LINES, PT |
  | PAN | PELAYARAN NUSANTARA PANURJWAN, PT |
  | CTP | CARAKA TIRTA PERKASA, PT |
  | TMS | TEMAS SHIPPING, PT |

  Kode lain: nama agen di *Master agen* yang kata pertamanya sama dengan nama kapal; jika tidak ada, peringatan dan D4 diisi manual.
- D5/D6 voyage in/out dari kolom **OPR. Voyage** di Vessel Voyage (bukan kode TOS `MGON-0002`). Formatnya "voyage in / voyage out". Untuk kode berhuruf, akhiran /tahun dibuang: `BJ596S/2026 / BJ596S/2026` jadi `BJ596S` (dikonfirmasi pengguna). Voyage angka dipertahankan apa adanya: `18/2026` tetap `18/2026`, `07/26 / 08/26` jadi in `07/26` dan out `08/26`. Di PDF teks kolom ini sering terpotong ke beberapa baris; script menyambungnya kembali. Jika Vessel Voyage tidak dilampirkan, D5/D6 dikosongkan dan muncul peringatan.
- H4 POD dan H5 POL: pelabuhan tujuan dan asal muatan LD, diubah ke nama lewat sheet PORTCODE. Mengikuti contoh: H5 = BANJARMASIN.
- D9 Domestik jika semua kode pelabuhan diawali `ID`, selain itu International. D11 tipe palka dari *Master Kapal* jika ada; jika tidak, nilai bawaan template dipertahankan.
- D12:E16: ATA (dari `--ata`), ATB = Berthing, ATCommence = Work Start, ATComplete = Work End, ATD = Departure. Kolom D dan E diisi sama.
- E20/F20 jumlah box bongkar/muat. E21/F21 TEUs sebagai rumus `=n20*1+n40*2` (ISO berawalan `2` = 20 kaki, lainnya 2 TEUs).
- Baris 39-42 crane, urut dari yang mulai paling awal. CC04 jadi QCC04 sesuai *Master Alat*. Jika crane pertama mulai tepat saat commence, E39 tetap memakai rumus `=E14`.
- L20:M23 bongkar/muat per crane. Produktivitas per jam N33.. (4 kolom per crane: DISC, LOAD, OTH, OTH AB), dihitung dari `Complete Date` dengan slot jam yang sama seperti rumus L/M template (commence s/d jam bulat berikutnya, lalu per jam).
- Baris 56: NOT1 bawaan template (Lashing, ATB s/d `=E14`). Baris 57 dan seterusnya: QC Stoppage per crane, urut waktu. Kode diambil dari *Master NOT IT*: IDLE TIME jadi IDLE, NOT DURING jadi NOT2, NOT PRE jadi NOT1, NOT POST jadi NOT3. Setelah itu baris kapal: Vessel Stoppage yang valid, ditambah NOT3 default (Complete s/d ATD, `not3_default`).
- Baris 47-51 alat lapangan, hanya jika diberikan lewat config.

**Summary_NOT_IT kolom C**: jam per jenis hambatan, dijumlah dari daftar NOT/IDLE. Sudah diuji: hasilnya sama persis dengan file contoh 55. Rest (N2IRE) dan N1ILU memang tidak ada di daftar summary.

**Vessel_Information!DK8**: paragraf analisis hambatan.

**Performance_Crane** (`scripts/macro_sim.py`): tiruan Python dari macro `MULAI2`, termasuk `validasi()`, `QCCWork`, dan `CekNot`. Hasilnya timeline per menit B61:I.. (Work/NOT/IDLE/ALL STOP, beserta warnanya), G43/H43, dan G46:G48. Sudah diuji dengan file contoh 55: 1.493 baris, nilai, warna, dan totalnya identik dengan hasil macro asli. Penambahan waktu per menit sengaja meniru float VBA (`DateAdd` berulang), sehingga menit di batas akhir stoppage terhitung sama seperti di Excel. Waktu ditulis dengan 15 digit signifikan, seperti cara Excel menyimpannya. Opsi `--tanpa-macro` melewati langkah ini.

**Tidak diisi**: baris rumus/array formula.

## Data yang tidak ada di export TOS

| Data | Cara mengisi |
|---|---|
| ATA | PDF Vessel Voyage, atau `--ata` / `"ata"` di config (yang manual diutamakan). Jika tidak ada, E12 dibiarkan kosong dan muncul peringatan. |
| Alat lapangan (RTG/HT/SL/RS/E-RTG) | PDF Manning & Deployment, atau `"alat_lapangan"` di config, lihat `config.contoh.json`. Manning berlaku per shift: minta semua PDF Manning selama kapal sandar, lalu sebutkan file dan shift yang dipakai (`sumber_tambahan.alat_lapangan_dari` di ringkasan). |
| Jumlah ponton | `"jumlah_ponton"` |
| Shipping line yang tidak bisa ditebak | `--shipping-line` atau `"operator_ke_agen"` |
| Voyage (jika Vessel Voyage tidak ada) | `--voyage` / `"voyage"` dan `"voyage_out"` di config |

Tanyakan data ini ke pengguna jika belum diberikan. Jangan mengarang nilainya.

## Aturan validasi (mengikuti macro `validasi()`)

- IDLE/NOT2 harus berada di dalam jam kerja crane. Jika di luar, script menggeser jamnya ke batas jam kerja dan memberi peringatan.
- Vessel Stoppage NOT1 hanya dipakai jika berada di antara ATB dan Commence, NOT3 jika di antara Complete dan ATD. Selain itu dilewati dengan peringatan, karena TOS kadang menulis Rest kru sebagai NOT PRE.
- Stoppage yang tumpang tindih pada crane yang sama tetap ditulis sesuai TOS, tetapi diberi peringatan karena durasinya terhitung dua kali. Tanyakan ke pengguna apakah baris duplikat perlu dihapus.

## Contoh gaya teks DK8

> Hambatan terbesar adalah Rest (NOT During) 5,4 jam, berupa istirahat terjadwal termasuk istirahat & ibadah Jum'at. Idle tertinggi adalah Waiting Truck 3,0 jam, ditambah Waiting Container 1,7 jam, terutama karena clash receiving di CY 4 dan CY 1 serta HT muat antri di blok/slot yang sama. Hambatan lain kecil: atur stabilitas kapal 0,7 jam, close hatch hidrolik 0,6 jam, dan tunggu pilot/tug 0,6 jam.

## Catatan teknis

- File ditulis langsung ke XML di dalam paket (`scripts/xlsx_xml.py`). Jangan menyimpan template dengan openpyxl, karena openpyxl membuang validasi data x14, conditional formatting x14, dan gambar WMF.
- `calcChain.xml` dihapus dan `fullCalcOnLoad` diaktifkan, sehingga Excel menghitung ulang semua rumus saat file dibuka.
- PDF dibaca dengan `pdftotext -layout` (paket poppler-utils). Jika pdftotext tidak ada (mis. di Windows), Vessel Voyage dibaca dengan `pypdf` (mode layout) dan Manning & Deployment dari posisi tiap operasi teks pypdf (`chars_layout`); hasil laporannya identik.
- Script hanya butuh `openpyxl` dan `pypdf` (pure Python). `xlsx_xml.py` memakai `xml.etree` bawaan Python, bukan lxml, karena Smart App Control / Application Control di Windows memblokir DLL lxml, Pillow, dan cryptography ("An Application Control policy has blocked this file"). Deklarasi namespace asli disalin ulang ke elemen root agar `mc:Ignorable` tetap valid.
- Paket Windows tanpa AI ada di `windows/`: `isi_laporan.bat` (klik dua kali), `jalankan.py`, dan `BACA-SAYA.txt`. Susunan foldernya: `isi_laporan.bat`, `BACA-SAYA.txt`, `masukan/`, `hasil/`, `program/` (berisi ketiga script di `scripts/`, `jalankan.py`, dan `config.contoh.json`).
- Kalau pengguna tetap ingin menjalankan macro sendiri dan muncul "Cannot run the macro … Oval2_Click": file dari internet diblokir Windows. Solusinya: klik kanan file → Properties → centang **Unblock**, atau simpan di folder *Trusted Location*.
- AU32 Performance_Crane `#DIV/0!` saat tidak ada Close Hatch (rumus template `AU23/L23`).
- Cek hasil tanpa Excel: konversi dengan LibreOffice dalam mode recalc "always", lalu baca nilainya. Error `#N/A` di BE48:BG49, `#VALUE!` di AU202:AU203, dan Performance_Crane AX27:AX30 sudah ada di template aslinya.
