# Kinerja Terminal Petikemas Banjarmasin

Dashboard kinerja kunjungan kapal 2026, berdasarkan dashboard buatan Claude dan diperbarui dengan data Desember sementara dari Google Drive `Laporankinerjakapal/desember 2026`.

- `index.html`: dashboard utama Januari–Desember sementara, termasuk analisis Januari–November yang ditandai periodenya
- `data.json`: 981 kunjungan (939 Januari–November + 42 Desember sementara) dan penyebab henti
- `analisis-manajemen.html`: analisis komprehensif & acuan keputusan manajemen (Januari–November + Desember sementara) dengan lampiran audit angka
- `kapal.html` + `kapal.json`: detail kinerja per kapal Januari–Desember sementara (42 kapal Desember dari folder kapal Drive; gate receiving/delivery masih November)
- `simulasi.html`: simulasi jumlah kapal pelayaran dengan skenario Desember sementara
- `direksi.html`: ringkasan satu layar untuk manajemen/direksi (angka kapal Desember dihitung ulang sinkron; YOR/dwelling/kapal Working snapshot TOS manual)
- `perbarui.html`: menyiapkan `data.json` baru dari file Excel kinerja
- `data/kpi-tambahan.json` + `js/kpi-audit-enhancer.js`: indikator bottleneck & kualitas laba (WITA), dihitung ulang dari data.json
- `manifest.webmanifest`, `sw.js`, `icons/`: PWA, bisa dipasang di layar utama

Data per 15 Desember 2026: Desember sementara 42 kapal, 21.547 box, 25.777 TEUs (bongkar 11.304 box, muat 10.243 box). Januari–Desember sementara 981 kapal, 479.801 box, 571.769,5 TEUs. Sumber Desember: `12-2026 Laporan Kinerja Seluruh Kapal (Desember).xlsx` + folder `kapal` di Drive `Laporankinerjakapal/desember 2026`, disinkronkan otomatis oleh `sinkron_drive.py`.

Website: https://terminal-petikemas-banjarmasin.github.io/Terminal-Petikemas-Banjarmasin/
