#!/usr/bin/env python3
"""Hitung BOR (Berth Occupancy Ratio) dermaga TPK Banjarmasin dari export Vessel Voyage TOSNOS.

BOR = sum (LOA + 5 m) x jam sandar / (panjang dermaga 600 m x 24 jam x jumlah hari) x 100%
(Laporan BOR BTP; sama dengan website Kinerja Terminal Banjarmasin). Hasil: BOR periode, per hari,
per minggu (Senin-Minggu), rata-rata jumlah kapal di dermaga, dan tanda peringatan dini bila BOR
mingguan >= 45% atau rata-rata kapal >= 2,4 (ambang dari analisis website Kinerja Terminal).

Mesin hitung (baca Excel, LOA kapal, rumus) dipakai bersama dengan skill hitung-yor-dwelling-time.
"""
import argparse
import datetime as dt
import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
SHARED = os.path.normpath(os.path.join(HERE, "..", "..", "hitung-yor-dwelling-time", "scripts"))
for p in (SHARED, HERE):  # paket mandiri: hitung_yor_dt.py ada di folder yang sama
    if p not in sys.path:
        sys.path.insert(0, p)

import hitung_yor_dt as hy  # noqa: E402

HARI = ("Sen", "Sel", "Rab", "Kam", "Jum", "Sab", "Min")


def potong(mulai, sampai, langkah):
    """Jendela [a, b) berurutan: langkah 'hari' atau 'minggu' (Senin 00:00), dipotong ke periode."""
    a = dt.datetime.combine(mulai.date(), dt.time())
    if langkah == "minggu":
        a -= dt.timedelta(days=a.weekday())
    while a < sampai:
        b = a + dt.timedelta(days=1 if langkah == "hari" else 7)
        yield max(a, mulai), min(b, sampai)
        a = b


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--sumber", nargs="+", required=True, help="file/folder export Vessel Voyage (.xlsx/.csv)")
    ap.add_argument("--mulai", help="awal periode 'YYYY-MM-DD HH:MM' (default: hari ATB paling awal)")
    ap.add_argument("--sampai", help="akhir periode 'YYYY-MM-DD HH:MM' (default/maks: waktu export data)")
    ap.add_argument("--config", help="JSON: panjang_dermaga_m, jarak_aman_m, loa_default_m, loa_kapal, "
                                     "ambang_bor_mingguan, ambang_kapal_sandar, kolom")
    ap.add_argument("--out", help="file .xlsx hasil (default: HASIL_BOR.xlsx di folder kerja)")
    ap.add_argument("--json-ringkasan")
    ap.add_argument("--periksa", action="store_true", help="tampilkan kolom yang terbaca, tanpa menghitung")
    a = ap.parse_args()

    cfg = {}
    if a.config:
        with open(a.config, encoding="utf-8") as f:
            cfg = json.load(f)
    paths = []
    for p in a.sumber:
        if os.path.isdir(p):
            for root, _, names in os.walk(p):
                paths += [os.path.join(root, n) for n in sorted(names)
                          if not n.startswith("~$") and n.lower().endswith((".xlsx", ".xlsm", ".xls", ".csv"))]
        else:
            paths.append(p)
    src = []
    for p in paths:
        hasil = [h for h in hy.kenali(p, cfg) if h[0] == "voyage"]
        if not hasil:
            hy.warn("File %s bukan Vessel Voyage (perlu kolom Vessel Name, ATB, ATD, Calling Status); "
                    "jalankan --periksa dan isi \"kolom\": {\"voyage\": {...}} di config" % os.path.basename(p))
        src += [(p, sheet, rows, h) for _, sheet, rows, h in hasil]
    if a.periksa:
        for p, sheet, rows, (awal, hdr, peta) in src:
            print("-> %s [%s] Vessel Voyage; kolom: %s" % (os.path.basename(p), sheet, json.dumps(
                {k: hdr[i] for k, i in peta.items()}, ensure_ascii=False)))
        return 0
    if not src:
        raise SystemExit("Tidak ada file Vessel Voyage yang terbaca")

    data = hy.kapal_voyage(src, cfg)
    ks, batas = data["kapal"], data["batas"]
    if not ks or batas is None:
        raise SystemExit("Vessel Voyage tidak berisi kapal yang sandar")

    def jam(s):
        t = hy.waktu(s) if s else None
        if s and not t:
            raise SystemExit("Format waktu tidak dikenali: %r" % s)
        return t
    mulai = jam(a.mulai) or hy.awal_bor_default(ks, batas)
    sampai = jam(a.sampai)
    if sampai is None or sampai > batas:
        if sampai is not None:
            hy.warn("Akhir periode dipotong ke %s (data Vessel Voyage tercatat sampai jam itu; hari terakhir "
                    "belum lengkap)" % batas.strftime("%d-%m-%Y %H:%M"))
        sampai = batas
    awal_data = min([k["atb"] for k in ks if k["akhir"]] or [mulai])
    if mulai < awal_data:
        hy.warn("Kapal paling awal di data sandar %s, setelah awal periode: export Vessel Voyage mulai lebih "
                "awal agar kapal yang sudah sandar sebelum periode ikut terhitung" % awal_data.strftime("%d-%m-%Y %H:%M"))

    total = hy.bor_periode(data, mulai, sampai)
    if total is None:
        raise SystemExit("Periode kosong")
    ambang_bor = float(cfg.get("ambang_bor_mingguan", 45))
    ambang_kapal = float(cfg.get("ambang_kapal_sandar", 2.4))
    harian = [hy.bor_periode(data, x, y) for x, y in potong(mulai, sampai, "hari")]
    mingguan = [hy.bor_periode(data, x, y) for x, y in potong(mulai, sampai, "minggu")]
    harian = [h for h in harian if h]
    mingguan = [m for m in mingguan if m]
    for m in mingguan:
        m["waspada"] = m["bor"] >= ambang_bor or m["rata2_kapal_sandar"] >= ambang_kapal
    for h in harian:
        h["lengkap"] = h["jam_periode"] >= 24

    def tgl(t):
        return t.strftime("%d-%m-%Y %H:%M")
    baris = ["BOR %s s.d. %s: %s%% (rata-rata %s kapal di dermaga, %d kunjungan)" % (
        tgl(mulai), tgl(sampai), hy.fmt(total["bor"]), hy.fmt(total["rata2_kapal_sandar"]), len(total["detail"]))]
    baris.append("  = %s meter-jam / (%s m x %s jam) x 100%%" % (
        hy.fmt(total["meter_jam"], 1), hy.fmt(total["panjang_dermaga_m"], 0), hy.fmt(total["jam_periode"], 1)))
    for h in harian:
        baris.append("  %s %s  BOR %6s%%  kapal %s%s" % (HARI[h["periode"][0].weekday()],
                                                       h["periode"][0].strftime("%d-%m"), hy.fmt(h["bor"]),
                                                    hy.fmt(h["rata2_kapal_sandar"]),
                                                    "" if h["lengkap"] else " (hari belum lengkap)"))
    for m in mingguan:
        baris.append("Minggu %s s.d. %s: BOR %s%%, rata-rata %s kapal%s" % (
            m["periode"][0].strftime("%d-%m"), (m["periode"][1] - dt.timedelta(seconds=1)).strftime("%d-%m"),
            hy.fmt(m["bor"]), hy.fmt(m["rata2_kapal_sandar"]),
            "  <-- WASPADA: mencapai ambang %g%% / %s kapal, jalankan percepatan sebelum antrean terbentuk"
            % (ambang_bor, hy.fmt(ambang_kapal, 1))
            if m["waspada"] else ""))
    teks = "\n".join(baris)
    print(teks)

    out = a.out or "HASIL_BOR.xlsx"
    tulis_excel(out, total, harian, mingguan, ambang_bor, ambang_kapal)
    ring = {"output": os.path.abspath(out), "periode": [mulai, sampai], "bor": total["bor"],
            "rata2_kapal_sandar": total["rata2_kapal_sandar"], "meter_jam": total["meter_jam"],
            "harian": [{"tanggal": h["periode"][0].date(), "bor": h["bor"], "kapal": h["rata2_kapal_sandar"],
                        "lengkap": h["lengkap"]} for h in harian],
            "mingguan": [{"mulai": m["periode"][0], "sampai": m["periode"][1], "bor": m["bor"],
                          "kapal": m["rata2_kapal_sandar"], "waspada": m["waspada"]} for m in mingguan],
            "teks": teks, "peringatan": hy.PERINGATAN}
    if a.json_ringkasan:
        with open(a.json_ringkasan, "w", encoding="utf-8") as f:
            json.dump(ring, f, ensure_ascii=False, indent=2, default=str)
    return 0


def tulis_excel(out, total, harian, mingguan, ambang_bor, ambang_kapal):
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = openpyxl.Workbook()
    putih, biru = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="2F75B5")
    kuning = PatternFill("solid", fgColor="FFE699")

    def judul(ws, kolom):
        ws.append(kolom)
        for c in ws[ws.max_row]:
            c.font, c.fill, c.alignment = putih, biru, Alignment(horizontal="center", wrap_text=True)

    ws = wb.active
    ws.title = "Ringkasan"
    m0, m1 = total["periode"]
    ws.append(["BOR DERMAGA TPK BANJARMASIN"])
    ws["A1"].font = Font(bold=True, size=14)
    ws.append(["Periode", "%s s.d. %s" % (m0.strftime("%d-%m-%Y %H:%M"), m1.strftime("%d-%m-%Y %H:%M"))])
    ws.append(["BOR %", total["bor"]])
    ws.cell(ws.max_row, 1).font = ws.cell(ws.max_row, 2).font = Font(bold=True)
    ws.append(["Rata-rata kapal di dermaga", total["rata2_kapal_sandar"]])
    ws.append(["Kunjungan kapal dihitung", len(total["detail"])])
    ws.append(["Rumus", "sum (LOA + 5 m) x jam sandar / (%s m x %s jam) x 100%% = %s / %s" % (
        hy.fmt(total["panjang_dermaga_m"], 0), hy.fmt(total["jam_periode"], 1), hy.fmt(total["meter_jam"], 1),
        hy.fmt(total["panjang_dermaga_m"] * total["jam_periode"], 0))])
    ws.append(["Ambang waspada", "BOR mingguan >= %g%% atau rata-rata kapal >= %s (website Kinerja Terminal)"
               % (ambang_bor, hy.fmt(ambang_kapal, 1))])
    ws.append([])
    judul(ws, ["Minggu", "BOR %", "Rata-rata kapal", "Status"])
    for m in mingguan:
        ws.append(["%s s.d. %s" % (m["periode"][0].strftime("%d-%m-%Y"),
                                   (m["periode"][1] - dt.timedelta(seconds=1)).strftime("%d-%m-%Y")),
                   m["bor"], m["rata2_kapal_sandar"], "WASPADA" if m["waspada"] else "aman"])
        if m["waspada"]:
            for c in ws[ws.max_row]:
                c.fill = kuning
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 70

    ws = wb.create_sheet("Harian")
    judul(ws, ["Tanggal", "BOR %", "Rata-rata kapal", "Jam dihitung", "Kunjungan", "Catatan"])
    for h in harian:
        ws.append([h["periode"][0].date(), h["bor"], h["rata2_kapal_sandar"], h["jam_periode"], len(h["detail"]),
                   "" if h["lengkap"] else "hari belum lengkap"])
        ws.cell(ws.max_row, 1).number_format = "dd-mm-yyyy"
    for c, w in zip("ABCDEF", (14, 10, 16, 14, 11, 20)):
        ws.column_dimensions[c].width = w

    ws = wb.create_sheet("Per Kapal")
    judul(ws, ["Kapal", "Voyage", "Berth", "Status", "LOA (m)", "ATB", "ATD/ETD", "Dihitung dari",
               "Dihitung sampai", "Jam", "(LOA+5) x jam"])
    for d in total["detail"]:
        ws.append([d["nama"], d["kode"], d["berth"], d["status"].title(), d["loa"], d["atb"], d["atd"],
                   d["mulai_hitung"], d["akhir_hitung"], d["jam"], d["meter_jam"]])
    for row in ws.iter_rows(min_row=2):
        for c in row:
            if isinstance(c.value, dt.datetime):
                c.number_format = "dd-mm-yyyy hh:mm"
    for c in "ABCDEFGHIJK":
        ws.column_dimensions[c].width = 17
    for w in wb.worksheets:
        w.page_setup.orientation = "landscape"
        w.sheet_properties.pageSetUpPr.fitToPage = True
        w.page_setup.fitToWidth, w.page_setup.fitToHeight = 1, 0
    wb.save(out)


if __name__ == "__main__":
    sys.exit(main())
