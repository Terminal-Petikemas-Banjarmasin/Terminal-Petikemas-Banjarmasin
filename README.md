# Kinerja Terminal Petikemas Banjarmasin

Dashboard kinerja kunjungan kapal 2026, berdasarkan dashboard buatan Claude dan diperbarui dengan data Desember sementara dari Google Drive `Laporankinerjakapal/desember 2026`.

- `index.html`: dashboard utama Januari–Desember sementara, termasuk analisis Januari–November yang ditandai periodenya
- `data.json`: 1.029 kunjungan (939 Januari–November + 90 Desember sementara) dan penyebab henti
- `analisis-manajemen.html`: analisis komprehensif & acuan keputusan manajemen (Januari–November + Desember sementara) dengan lampiran audit angka
- `kapal.html` + `kapal.json`: detail kinerja per kapal Januari–Desember sementara (88 kapal Desember dari folder kapal Drive; PULAU LAYANG dan ICON CORINTUS (kapal ke-90, ATD kosong) dari rekap terkoreksi, file .xlsm belum ada; gate receiving/delivery masih November)
- `simulasi.html`: simulasi jumlah kapal pelayaran dengan skenario Desember sementara
- `direksi.html`: ringkasan satu layar untuk manajemen/direksi (angka kapal Desember dihitung ulang sinkron; YOR/dwelling/kapal Working snapshot TOS manual)
- `perbarui.html`: menyiapkan `data.json` baru dari file Excel kinerja
- `data/kpi-tambahan.json` + `js/kpi-audit-enhancer.js`: indikator bottleneck & kualitas laba (WITA), dihitung ulang dari data.json
- `manifest.webmanifest`, `sw.js`, `icons/`: PWA, bisa dipasang di layar utama

Data per 31 Desember 2026: Desember sementara 90 kapal, 46.659 box, 55.421 TEUs (UC digabung ke bongkar+muat, Others kosong; keputusan Rendy 30 Des 10.27 WITA). Januari–Desember sementara 1.029 kapal, 504.913 box, 601.413,5 TEUs. Sumber Desember: `12-2026 Laporan Kinerja Seluruh Kapal (Desember).xlsx` + folder `kapal` di Drive `Laporankinerjakapal/desember 2026`, diperbarui manual versi 90 pukul 22.40 WITA (ICON CORINTUS masuk Desember, ATD kosong); sinkron Drive menyusul sesudah rekap Drive 90 kapal.

Website: https://terminal-petikemas-banjarmasin.github.io/Terminal-Petikemas-Banjarmasin/
