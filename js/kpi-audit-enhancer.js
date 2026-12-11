/* Indikator pendukung bottleneck & kualitas laba.
   Menghitung ulang dari data.json + data/kpi-tambahan.json (relatif, GitHub Pages/offline).
   Zona waktu terminal WITA (Asia/Makassar). Null ditampilkan "belum ada data". */
(function () {
  'use strict';
  var TZ = 'Asia/Makassar';
  function fmt(v, d) {
    if (v == null || !isFinite(v)) return 'belum ada data';
    return v.toLocaleString('id-ID', { minimumFractionDigits: d || 0, maximumFractionDigits: d || 0 });
  }
  function set(id, text) { var e = document.getElementById(id); if (e) e.textContent = text; }
  function mean(a) { return a.length ? a.reduce(function (s, x) { return s + x; }, 0) / a.length : null; }

  Promise.all([
    fetch('data/kpi-tambahan.json').then(function (r) { return r.json(); }),
    fetch('data.json').then(function (r) { return r.json(); })
  ]).then(function (res) {
    var kpi = res[0], D = res[1];
    var dec = D.r.filter(function (r) { return r.m === 12; });
    var decCauses = D.c.filter(function (c) { return c[0] === 12; });
    function causeSum(pred) {
      return decCauses.filter(function (c) { return pred(c[2]); })
        .reduce(function (s, c) { return s + c[3]; }, 0);
    }
    // Semua varian Waiting Truck*/Waiting Container* (jam crane), seperti angka tampil.
    var truckAll = causeSum(function (n) { return n.indexOf('Waiting Truck') === 0; });
    var contAll = causeSum(function (n) { return n.indexOf('Waiting Container') === 0; });
    var truckPure = causeSum(function (n) { return n === 'Waiting Truck'; });
    var contPure = causeSum(function (n) { return n === 'Waiting Container'; });
    var perVessel = dec.length ? (truckAll + contAll) / dec.length : null;
    var purePerVessel = dec.length ? (truckPure + contPure) / dec.length : null;

    // Kartu live YOR & dwelling (TOS, diperbarui tiap 2 jam).
    var ly = kpi.liveYor || {}, ld = kpi.liveDwelling || {}, lc = ld.categories || {};
    if (ly.densityPct != null) {
      set('live-yor-nilai', fmt(ly.densityPct, 2) + '%');
      // Box/blok terpadat bisa null bila snapshot TOS terbaru tidak memuatnya;
      // jangan tampilkan angka snapshot lama seolah-olah snapshot ini.
      var yorMeta = fmt(ly.teu) + ' dari ' + fmt(ly.capacityTeu) + ' TEU terisi';
      if (ly.box != null) yorMeta += ' · ' + fmt(ly.box) + ' box';
      yorMeta += ' · tersedia ' + fmt(ly.availableTeu) + ' TEU';
      if (ly.densestBlock && ly.densestBlock.name) {
        yorMeta += ' · blok terpadat ' + ly.densestBlock.name + ' ' +
          fmt(ly.densestBlock.densityPct, 2) + '% (' + fmt(ly.densestBlock.teu) + '/' +
          fmt(ly.densestBlock.capacityTeu) + ' TEU)';
      }
      yorMeta += '. Density resmi TOS termasuk BF3 (700 TEU kosong); tanpa BF3 ' +
        fmt(ly.teu / (ly.capacityTeu - 700) * 100, 2) + '%.';
      if (ly.box == null || !ly.densestBlock) {
        yorMeta += ' Jumlah box dan blok terpadat snapshot ini belum ada data.';
      }
      set('live-yor-meta', yorMeta);
    }
    if (ld.totalDays != null) {
      if (ld.period) set('live-dwelling-label', 'Dwelling Time · ' + ld.period);
      set('live-dwelling-nilai', fmt(ld.totalDays, 2) + ' hari');
      set('live-dwelling-meta', 'Rata-rata ' + fmt(ld.containers) + ' container selesai keluar yard · Bongkar Full ' +
        fmt(lc.bongkarFullDays, 2) + ' hari · Bongkar Empty ' + fmt(lc.bongkarEmptyDays, 2) +
        ' hari · Muat Full ' + fmt(lc.muatFullDays, 2) + ' hari · Muat Empty ' + fmt(lc.muatEmptyDays, 2) + ' hari.');
    }
    if (ly.asOfWita || ld.asOfWita) {
      // YOR dan dwelling bisa berasal dari snapshot jam berbeda; sebut keduanya.
      function tglJam(s) {
        if (!s) return null;
        var p = s.split(' '), d = p[0].split('-');
        var bln = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];
        return (+d[2]) + ' ' + bln[+d[1] - 1] + ' ' + d[0] +
          (p[1] ? ' pukul ' + p[1].replace(':', '.') + ' WITA' : '');
      }
      var bagian = [];
      if (ly.asOfWita) bagian.push('YOR ' + tglJam(ly.asOfWita));
      if (ld.asOfWita) bagian.push('dwelling ' + (ld.period ? ld.period + ' ' : '') + tglJam(ld.asOfWita));
      set('live-yor-dwelling-asof', 'Snapshot TOS: ' + bagian.join(' · ') +
        '. Angka November dari form input di bawah tetap sebagai pembanding, tidak diganti.');
    }

    // Kartu 1: antrean labuh (real-time belum tersinkron; jangan dikarang).
    var live = kpi.liveBerthStatus || {};
    if (live.vesselsWaitingAnchorage == null) {
      set('kpi-antrean-nilai', 'Belum disinkronkan');
    } else {
      set('kpi-antrean-nilai', fmt(live.vesselsWaitingAnchorage) + ' kapal');
    }
    var over72 = dec.filter(function (r) { return (r.wt || 0) > 72; }).length;
    var antreanMeta = 'Pemicu eskalasi ≥' + (live.escalationTriggerAnchorage || 4) +
      ' kapal di labuh · Desember sementara: ' + over72 + ' kapal selesai menunggu >72 jam';
    if (live.vesselsWorking && live.vesselsWorking.length) {
      var tglW = live.asOfWita ? live.asOfWita.split(' ')[0].split('-') : null;
      var blnW = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];
      antreanMeta += ' · Kapal Working' + (tglW ? ' ' + (+tglW[2]) + ' ' + blnW[+tglW[1] - 1] : '') +
        ': ' + live.vesselsWorking.join(', ');
    }
    set('kpi-antrean-meta', antreanMeta);

    // Kartu 2: intensitas crane Desember = rata-rata sederhana BSH ET / BCH ET.
    var bch = mean(dec.map(function (r) { return r.bch; }));
    var bsh = mean(dec.map(function (r) { return r.bsh; }));
    var crane = (bch && bsh) ? bsh / bch : null;
    set('kpi-crane-nilai', crane == null ? 'belum ada data' : fmt(crane, 2) + ' unit');
    set('kpi-crane-meta', 'BSH ET ' + fmt(bsh, 1) + ' ÷ BCH ET ' + fmt(bch, 1) +
      ' (rata-rata sederhana per kapal, ' + dec.length + ' kapal) · Target ≥1,50');

    // Kartu 3: dwelling & YOR.
    var dw = (kpi.bottleneckKpis || {}).dwellingTimeDays || {};
    var yor = (kpi.bottleneckKpis || {}).yardOccupancyPct || {};
    if (dw.importFull == null && dw.exportFull == null) {
      set('kpi-dwelling-nilai', 'Data belum masuk');
    } else {
      set('kpi-dwelling-nilai', 'Impor ' + fmt(dw.importFull, 2) + ' hari · Ekspor ' + fmt(dw.exportFull, 2) + ' hari');
    }
    set('kpi-dwelling-meta', 'Empty ' + fmt(dw.empty, 2) + ' hari (target ' + fmt(dw.targetDays, 1) +
      ' hari, Nov) · YOR agregat Nov ' + fmt(yor.aggregateNov, 0) + '% · terpadat ' +
      (yor.highestBlockName || 'belum ada data') + ' ' + fmt(yor.highestBlockYorPct, 0) +
      '% (16–30 Nov) · target maks ' + fmt(yor.targetMaxPct, 0) + '%');

    // Kartu 4: TRT & availability (null = belum ada data).
    var tg = (kpi.bottleneckKpis || {}).truckAndGate || {};
    var av = (kpi.bottleneckKpis || {}).equipmentAvailabilityPct || {};
    if (tg.htRoundTimeMinutes == null && av.qcc == null && av.rtg == null) {
      set('kpi-trt-nilai', 'Data belum masuk');
    } else {
      set('kpi-trt-nilai', 'TRT ' + fmt(tg.htRoundTimeMinutes) + ' mnt · QCC ' + fmt(av.qcc, 1) + '% · RTG ' + fmt(av.rtg, 1) + '%');
    }
    set('kpi-trt-meta', 'Pantau rasio HT/crane (target ' + (tg.targetHtPerCrane || 5) +
      '), availability QCC & RTG (target ' + fmt(av.targetAvailabilityPct, 0) + '%)');

    // Kartu 5 & 6: keuangan BPR saja, dihitung dari nilai eksak.
    var fin = kpi.financialQualityJanNov || {};
    var teu = (fin.officialTeusJanNov != null ? fin.officialTeusJanNov : fin.officialTeusYtd);
    if (teu) {
      set('kpi-revteu-nilai', 'Rp ' + fmt(fin.operatingRevenueRp / teu));
      set('kpi-revteu-meta', 'Petikemas Rp ' + fmt(fin.containerRevenueRp / teu) +
        '/TEU · Beban Rp ' + fmt(fin.operatingExpenseRp / teu) + '/TEU · ' + fmt(teu, 1) + ' TEUs (BPR Nov)');
      var gap = fin.depreciationRkapRp - fin.depreciationActualRp;
      var normalized = fin.reportedOperatingProfitRp - gap;
      var unb = fin.unbilledMaintenanceRp || {};
      var accrual = (unb.ptBima == null && unb.ptLegi == null && unb.other == null)
        ? null : (unb.ptBima || 0) + (unb.ptLegi || 0) + (unb.other || 0);
      if (accrual == null) {
        set('kpi-laba-nilai', 'Rp ' + fmt(normalized / 1e9, 2) + ' M*');
        set('kpi-laba-meta', '*Setelah normalisasi penyusutan Rp ' + fmt(gap / 1e9, 1) +
          ' M; belum dikurangi akrual pemeliharaan PT BIMA & PT LEGI (nilainya tidak ada di BPR)');
      } else {
        set('kpi-laba-nilai', 'Rp ' + fmt((normalized - accrual) / 1e9, 2) + ' M');
        set('kpi-laba-meta', 'Setelah normalisasi penyusutan Rp ' + fmt(gap / 1e9, 1) +
          ' M dan akrual pemeliharaan Rp ' + fmt(accrual / 1e9, 2) + ' M (estimasi)');
      }
    }

    // Rekonsiliasi truk/kontainer Desember di panel.
    set('kpi-rekonsiliasi-truk',
      'Rekonsiliasi Desember: nama murni Waiting Truck ' + fmt(truckPure, 1) + ' jam + Waiting Container ' +
      fmt(contPure, 1) + ' jam = ' + fmt(truckPure + contPure, 1) + ' jam (' + fmt(purePerVessel, 1) +
      ' jam crane/kapal). Angka tampil ' + fmt(perVessel, 1) + ' jam crane/kapal memasukkan semua varian: ' +
      'Waiting Truck* ' + fmt(truckAll, 1) + ' jam + Waiting Container* ' + fmt(contAll, 1) + ' jam = ' +
      fmt(truckAll + contAll, 1) + ' jam ÷ ' + dec.length + ' kapal.');

    // Banner audit: hanya bila angka tampil berbeda dari hitungan data mentah.
    var warnings = [];
    var host = document.getElementById('kpi-tambahan-audit');
    var displayed = host ? parseFloat(host.getAttribute('data-displayed-truck-dec')) : NaN;
    if (isFinite(displayed) && perVessel != null && Math.abs(perVessel - displayed) > 0.2) {
      warnings.push('Menunggu truk/kontainer Desember tampil ' + fmt(displayed, 1) +
        ' jam crane/kapal, hitungan data mentah ' + fmt(perVessel, 1) + ' jam crane/kapal.');
    }
    var banner = document.getElementById('kpi-audit-alert');
    if (banner && warnings.length) {
      banner.hidden = false;
      banner.textContent = 'Peringatan audit kalkulasi: ' + warnings.join(' ');
    }

    var sync = document.getElementById('kpi-last-sync');
    if (sync && kpi.lastSyncIso) {
      sync.textContent = 'Sinkron terakhir ' + new Date(kpi.lastSyncIso).toLocaleString('id-ID', {
        timeZone: TZ, day: 'numeric', month: 'long', year: 'numeric',
        hour: '2-digit', minute: '2-digit', hour12: false
      }).replace('.', ':') + ' WITA';
    }
  }).catch(function () { /* fallback statis di HTML tetap tampil */ });
})();
