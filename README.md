# Kinerja Terminal Petikemas Banjarmasin

Dashboard kinerja kunjungan kapal 2026, berdasarkan dashboard buatan Claude dan diperbarui dengan data Desember sementara dari Google Drive `Laporankinerjakapal/desember 2026`.

- `index.html`: dashboard utama Januari–Desember sementara, termasuk analisis Januari–November yang ditandai periodenya
- `data.json`: 1.027 kunjungan (939 Januari–November + 88 Desember sementara) dan penyebab henti
- `analisis-manajemen.html`: analisis komprehensif & acuan keputusan manajemen (Januari–November + Desember sementara) dengan lampiran audit angka
- `kapal.html` + `kapal.json`: detail kinerja per kapal Januari–Desember sementara (88 kapal Desember dari folder kapal Drive; gate receiving/delivery masih November)
- `simulasi.html`: simulasi jumlah kapal pelayaran dengan skenario Desember sementara
- `direksi.html`: ringkasan satu layar untuk manajemen/direksi (angka kapal Desember dihitung ulang sinkron; YOR/dwelling/kapal Working snapshot TOS manual)
- `perbarui.html`: menyiapkan `data.json` baru dari file Excel kinerja
- `data/kpi-tambahan.json` + `js/kpi-audit-enhancer.js`: indikator bottleneck & kualitas laba (WITA), dihitung ulang dari data.json
- `manifest.webmanifest`, `sw.js`, `icons/`: PWA, bisa dipasang di layar utama

Data per 31 Desember 2026: Desember sementara 88 kapal, 45.332 box, 53.934 TEUs (UC digabung ke bongkar+muat, Others kosong; keputusan Rendy 30 Des 10.27 WITA). Januari–Desember sementara 1.027 kapal, 503.586 box, 599.926,5 TEUs. Sumber Desember: `12-2026 Laporan Kinerja Seluruh Kapal (Desember).xlsx` + folder `kapal` di Drive `Laporankinerjakapal/desember 2026`, disinkronkan otomatis oleh `sinkron_drive.py`.

Website: https://terminal-petikemas-banjarmasin.github.io/Terminal-Petikemas-Banjarmasin/
