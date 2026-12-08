# Kinerja Terminal Petikemas Banjarmasin

Dashboard kinerja kunjungan kapal 2026, berdasarkan dashboard buatan Claude dan diperbarui dengan data Desember sementara dari Google Drive `Laporankinerjakapal/desember 2026`.

- `index.html`: dashboard utama Januari–Desember sementara, termasuk analisis Januari–November yang ditandai periodenya
- `data.json`: 962 kunjungan (939 Januari–November + 23 Desember sementara) dan penyebab henti
- `analisis-manajemen.html`: analisis komprehensif & acuan keputusan manajemen (Januari–November + Desember sementara) dengan lampiran audit angka
- `kapal.html` + `kapal.json`: detail kinerja per kapal Januari–Desember sementara (23 kapal Desember dari folder kapal Drive; gate receiving/delivery masih November)
- `simulasi.html`: simulasi jumlah kapal pelayaran dengan skenario Desember sementara
- `perbarui.html`: menyiapkan `data.json` baru dari file Excel kinerja
- `data/kpi-tambahan.json` + `js/kpi-audit-enhancer.js`: indikator bottleneck & kualitas laba (WITA), dihitung ulang dari data.json
- `manifest.webmanifest`, `sw.js`, `icons/`: PWA, bisa dipasang di layar utama

Data per 8 Desember 2026: Desember sementara 23 kapal, 12.014 box, 14.149 TEUs (bongkar 6.361 box, muat 5.653 box). Januari–Desember sementara 962 kapal, 470.268 box, 560.141,5 TEUs. Sumber Desember: `12-2026 Laporan Kinerja Seluruh Kapal (Desember).xlsx` + folder `kapal` di Drive `Laporankinerjakapal/desember 2026`, disinkronkan otomatis oleh `sinkron_drive.py`.

Website: https://terminal-petikemas-banjarmasin.github.io/Terminal-Petikemas-Banjarmasin/
