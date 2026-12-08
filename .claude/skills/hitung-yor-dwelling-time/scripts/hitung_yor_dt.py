#!/usr/bin/env python3
"""Hitung YOR (Yard Occupancy Ratio) dan Dwelling Time dari export TOSNOS/Palapa.

Sumber (List Reporting Terminal Petikemas):
  YOR            Palapa "Container yard blok summary"   (Praya: "YOR")
  Dwelling Time  Palapa "Terminal in/out"                (Praya: "Dwelling Time")
  Lama tumpuk    dari Terminal in/out: petikemas yang belum keluar pada akhir periode
                 (Praya: "Report Container long stay with tagihan storage")

Rumus:
  YOR blok  = TEU terisi / kapasitas TEU x 100%; YOR total = jumlah TEU terisi / jumlah kapasitas.
              Beberapa file blok summary (snapshot) -> YOR rata-rata periode.
  DT        = waktu keluar - waktu masuk (hari), petikemas yang KELUAR dalam periode;
              rata-rata per box, dipisah Import/Export/Transhipment dan Full/Empty.

Jenis file dikenali dari judul kolomnya. Bila kolom tidak terbaca, jalankan --periksa lalu isi
"kolom" di config (lihat config.contoh.json).

Hanya butuh openpyxl (file .xls perlu xlrd, atau simpan ulang sebagai .xlsx).
"""
import argparse
import collections
import csv
import datetime as dt
import json
import os
import re
import statistics
import sys

PERINGATAN = []


def warn(msg):
    PERINGATAN.append(msg)
    print("PERINGATAN: " + msg, file=sys.stderr)


# ------------------------------------------------------------------ baca file

def norm(s):
    return re.sub(r"[^a-z0-9]", "", str(s or "").lower())


def baca_lembar(path):
    """[(nama_sheet, [[sel,...], ...])] dari .xlsx/.xlsm/.xls/.csv."""
    low = path.lower()
    if low.endswith((".xlsx", ".xlsm")):
        import openpyxl
        import warnings
        warnings.filterwarnings("ignore", category=UserWarning)
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        out = [(ws.title, [list(r) for r in ws.iter_rows(values_only=True)]) for ws in wb.worksheets]
        wb.close()
        return out
    if low.endswith(".xls"):
        try:
            import xlrd
        except ImportError:
            raise SystemExit("File %s berformat .xls: pasang xlrd (pip install xlrd) atau buka di Excel "
                             "lalu Save As .xlsx" % os.path.basename(path))
        wb = xlrd.open_workbook(path)
        out = []
        for sh in wb.sheets():
            rows = []
            for r in range(sh.nrows):
                row = []
                for c in range(sh.ncols):
                    cell = sh.cell(r, c)
                    if cell.ctype == xlrd.XL_CELL_DATE:
                        row.append(xlrd.xldate.xldate_as_datetime(cell.value, wb.datemode))
                    else:
                        row.append(cell.value)
                rows.append(row)
            out.append((sh.name, rows))
        return out
    if low.endswith((".csv", ".txt")):
        with open(path, encoding="utf-8-sig", errors="replace", newline="") as f:
            data = f.read()
        try:
            dialect = csv.Sniffer().sniff(data[:4096], delimiters=",;\t|")
        except csv.Error:
            dialect = csv.excel
        return [(os.path.basename(path), [r for r in csv.reader(data.splitlines(), dialect)])]
    raise SystemExit("Format file tidak didukung: %s (pakai .xlsx, .xls, atau .csv)" % path)


# Peran kolom: daftar pola regex (fullmatch pada nama kolom yang dinormalisasi), urut prioritas.
POLA = {
    "yor": collections.OrderedDict([
        ("blok", [r"(yard)?(block|blok)(name|code|no|id)?", r"area", r"lapangan", r"yard"]),
        ("kapasitas", [r".*(capacity|kapasitas|kap|cap)(teus?|slots?|box)?", r"(total|max)(slot|teus?)s?",
                       r"slots?"]),
        ("yor_persen", [r"yor.*", r".*(occupancy|okupansi)(ratio|rate|persen|percent|pct)?",
                        r"(persen(tase)?|percent(age)?|pct|rasio|ratio)"]),
        ("terisi_teu", [r"(used|occupied|terisi|isi|stock|stok|existing|current|actual|jumlah|total)teus?",
                        r"teus?(used|occupied|terisi|isi|stock|stok)?"]),
        ("terisi_box", [r"(used|occupied|terisi|isi|stock|stok|existing|current|jumlah|total)(box|boxes|unit|cont|container)s?",
                        r"(box|boxes|unit)"]),
        ("c20", [r".*(?<![0-9])20(ft|feet|kaki)?", r".*20(ft|feet)?(box|unit|cont)?"]),
        ("c40", [r".*(?<![0-9])40(ft|feet|kaki|hc)?", r".*40(ft|feet|hc)?(box|unit|cont)?"]),
        ("c45", [r".*(?<![0-9])45(ft|feet|kaki)?", r".*45(ft|feet)?(box|unit|cont)?"]),
    ]),
    "inout": collections.OrderedDict([
        ("no_cont", [r"(container|cont|cntr|ctr|petikemas|peti)(no|number|nomor|id)?",
                     r"(no|nomor)(container|cont|cntr|petikemas)"]),
        ("masuk", [r"(gate)?in(time|date|datetime|tgl|tanggal|waktu)?", r"(time|date|tgl|tanggal|waktu)(gate)?in",
                   r"(tgl|tanggal|waktu|jam)?masuk", r"disch(arge)?(time|date|datetime)?", r"(complete)?in"]),
        ("keluar", [r"(gate)?out(time|date|datetime|tgl|tanggal|waktu)?",
                    r"(time|date|tgl|tanggal|waktu)(gate)?out", r"(tgl|tanggal|waktu|jam)?keluar",
                    r"load(ing)?(time|date|datetime)?", r"(complete)?out"]),
        ("via_masuk", [r"(in|masuk)(via|by|mode|moda|activity|move|type|from)", r"(via|moda)(in|masuk)"]),
        ("via_keluar", [r"(out|keluar)(via|by|mode|moda|activity|move|type|to)", r"(via|moda)(out|keluar)"]),
        ("ukuran", [r"(container|cont|cntr)?(size|ukuran|sz)", r"(size|ukuran)(type)?"]),
        ("fe", [r"fe", r"f?e?(full|status)?(empty)?(status)?", r"(full|fcl)(empty|mty)?", r"isi(kosong)?",
                r"status"]),
        ("kategori", [r"(category|kategori|cat|trade|impexp|exim|importexport|kegiatan|activity|jenis)",
                      r"(ie|ei)"]),
    ]),
}


def cocokkan(headers, jenis, paksa=None):
    """{peran: index kolom}. `paksa` = {peran: nama kolom persis} dari config."""
    nh = [norm(h) for h in headers]
    hasil = {}
    for peran, nama in (paksa or {}).items():
        if norm(nama) in nh:
            hasil[peran] = nh.index(norm(nama))
    for peran, pola in POLA[jenis].items():
        if peran in hasil:
            continue
        for p in pola:
            kand = [i for i, h in enumerate(nh) if h and i not in hasil.values() and re.fullmatch(p, h)]
            if kand:
                hasil[peran] = kand[0]
                break
    return hasil


def cari_header(rows, jenis, paksa=None):
    """Baris header terbaik (header 2 baris digabung); return (idx_data_mulai, headers, peta)."""
    best = None
    for i, row in enumerate(rows[:40]):
        cand = [str(c).strip() if c is not None else "" for c in row]
        variasi = [cand]
        if i + 1 < len(rows):  # header 2 tingkat: "Used" di atas "20' / 40'"
            bawah = [str(c).strip() if c is not None else "" for c in rows[i + 1]]
            mirip = sum(1 for c in rows[i + 1] if isinstance(c, str) and c.strip() and (
                not re.fullmatch(r"[\d.,:/\- ]+", c.strip()) or c.strip() in ("20", "40", "45")))
            if mirip >= 2:
                atas, last = [], ""
                for c in cand:
                    last = c or last
                    atas.append(last)
                variasi.append([("%s %s" % (a, b)).strip() if b else a for a, b in zip(atas, bawah + [""] * len(atas))])
        for k, hdr in enumerate(variasi):
            peta = cocokkan(hdr, jenis, paksa)
            inti = {"yor": ("blok",), "inout": ("masuk", "keluar")}[jenis]
            if not all(p in peta for p in inti):
                continue
            skor = len(peta)
            if best is None or skor > best[0]:
                best = (skor, i + 1 + k, hdr, peta)
    return best[1:] if best else None


def kenali(path, cfg):
    """Jenis laporan ('yor' / 'inout') dari judul kolom."""
    kolom = cfg.get("kolom") or {}
    hasil = []
    for sheet, rows in baca_lembar(path):
        for jenis in ("inout", "yor"):
            h = cari_header(rows, jenis, kolom.get(jenis))
            if h and (jenis == "yor" and any(p in h[2] for p in ("kapasitas", "terisi_teu", "yor_persen", "c20"))
                      or jenis == "inout" and "no_cont" in h[2]):
                hasil.append((jenis, sheet, rows, h))
                break
    return hasil


# ------------------------------------------------------------------ nilai sel

BULAN = {"jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "mei": 5, "jun": 6, "jul": 7, "aug": 8, "agu": 8,
         "agt": 8, "sep": 9, "oct": 10, "okt": 10, "nov": 11, "dec": 12, "des": 12}


def waktu(v):
    if isinstance(v, dt.datetime):
        return v
    if isinstance(v, dt.date):
        return dt.datetime.combine(v, dt.time())
    if isinstance(v, (int, float)) and 20000 < v < 80000:  # serial Excel
        return dt.datetime(1899, 12, 30) + dt.timedelta(days=float(v))
    s = str(v or "").strip()
    if not s or s in ("-", "0"):
        return None
    s = re.sub(r"\s+", " ", s)
    m = re.match(r"(\d{1,2})[ \-/]([A-Za-z]{3})[A-Za-z]*[ \-/](\d{2,4})(?:[ T](\d{1,2})[:.](\d{2})(?::(\d{2}))?)?", s)
    if m and m.group(2).lower() in BULAN:
        y = int(m.group(3))
        y += 2000 if y < 100 else 0
        return dt.datetime(y, BULAN[m.group(2).lower()], int(m.group(1)), int(m.group(4) or 0),
                           int(m.group(5) or 0), int(m.group(6) or 0))
    m = re.match(r"(\d{4})[\-/](\d{1,2})[\-/](\d{1,2})(?:[ T](\d{1,2})[:.](\d{2})(?::(\d{2}))?)?", s)
    if m:
        return dt.datetime(*[int(g or 0) for g in m.groups()])
    m = re.match(r"(\d{1,2})[\-/.](\d{1,2})[\-/.](\d{2,4})(?:[ T](\d{1,2})[:.](\d{2})(?::(\d{2}))?)?", s)
    if m:  # format Indonesia: hari-bulan-tahun
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        y += 2000 if y < 100 else 0
        return dt.datetime(y, mo, d, int(m.group(4) or 0), int(m.group(5) or 0), int(m.group(6) or 0))
    return None


def angka(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace("%", "").replace(" ", "")
    if not s or s == "-":
        return None
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
    elif "," in s:
        s = s.replace(",", "") if re.fullmatch(r"\d{1,3}(,\d{3})+", s) else s.replace(",", ".")
    elif re.fullmatch(r"\d{1,3}(\.\d{3})+", s):
        s = s.replace(".", "")
    try:
        return float(s)
    except ValueError:
        return None


def teu_ukuran(v):
    m = re.search(r"(20|40|45)", str(v or ""))
    if not m:
        return None
    return 1.0 if m.group(1) == "20" else 2.0


def fe_nilai(v):
    s = norm(v)
    if not s:
        return "?"
    if s in ("e", "mt", "mty", "empty", "kosong", "ept") or "empty" in s or "kosong" in s:
        return "EMPTY"
    if s in ("f", "full", "fcl", "lcl", "isi") or "full" in s:
        return "FULL"
    return "?"


KAPAL = re.compile(r"vessel|ship|kapal|vsl|disch|load|bongkar|muat|ves")
TRUK = re.compile(r"truck|truk|gate|trk|darat|delivery|receiv|dlv|rcv|trc")


def kategori_nilai(kat, via_in, via_out):
    s = norm(kat)
    if s:
        if "trans" in s or s in ("ts", "tsh", "t"):
            return "TRANSHIPMENT"
        if "imp" in s or "disch" in s or "bongkar" in s or s == "i":
            return "IMPORT"
        if "exp" in s or "load" in s or "muat" in s or s == "e":
            return "EXPORT"
    vi, vo = norm(via_in), norm(via_out)
    ki, ko = bool(KAPAL.search(vi)), bool(KAPAL.search(vo))
    ti, to = bool(TRUK.search(vi)), bool(TRUK.search(vo))
    if ki and ko:
        return "TRANSHIPMENT"
    if ki and (to or not vo):
        return "IMPORT"
    if ti and ko:
        return "EXPORT"
    if s:
        return str(kat).strip().upper()
    return "LAINNYA"


# ------------------------------------------------------------------ YOR

def hitung_yor(sumber, cfg):
    kap_cfg = {norm(k): float(v) for k, v in (cfg.get("kapasitas_blok") or {}).items()}
    kecuali = {norm(b) for b in cfg.get("blok_dikecualikan") or []}
    snapshot = []
    for path, sheet, rows, (mulai, hdr, peta) in sumber:
        blok = collections.OrderedDict()
        total_laporan = None
        # kolom YOR berupa rasio 0-1 (bukan persen) bila semua nilainya <= 1 dan tanpa tanda %
        kol_p = [row[peta["yor_persen"]] for row in rows[mulai:]
                 if "yor_persen" in peta and peta["yor_persen"] < len(row) and row[peta["yor_persen"]] not in (None, "")]
        rasio = bool(kol_p) and not any("%" in str(v) for v in kol_p) and \
            all((angka(v) or 0) <= 1.0 for v in kol_p) and any((angka(v) or 0) > 0 for v in kol_p)
        for row in rows[mulai:]:
            def ambil(p):
                return row[peta[p]] if p in peta and peta[p] < len(row) else None
            nama = str(ambil("blok") or "").strip()
            if not nama:
                continue
            if re.search(r"total|jumlah|grand", nama, re.I):
                total_laporan = angka(ambil("yor_persen"))
                if total_laporan is not None and rasio:
                    total_laporan *= 100
                continue
            if norm(nama) in kecuali:
                continue
            teu = angka(ambil("terisi_teu"))
            if teu is None and any(p in peta for p in ("c20", "c40", "c45")):
                teu = sum((angka(ambil(p)) or 0) * f for p, f in (("c20", 1), ("c40", 2), ("c45", 2)))
            kap = kap_cfg.get(norm(nama), angka(ambil("kapasitas")))
            persen = angka(ambil("yor_persen"))
            if persen is not None and rasio:
                persen *= 100
            if kap is None and teu is not None and persen:
                kap = teu / (persen / 100.0)
            if teu is None and kap and persen is not None:
                teu = kap * persen / 100.0
            if teu is None and kap is None and persen is None:
                continue
            b = blok.setdefault(nama, {"blok": nama, "terisi_teu": 0.0, "kapasitas_teu": 0.0, "box": 0.0})
            b["terisi_teu"] += teu or 0
            b["kapasitas_teu"] += kap or 0
            b["box"] += angka(ambil("terisi_box")) or sum(angka(ambil(p)) or 0 for p in ("c20", "c40", "c45"))
        for b in blok.values():
            b["yor"] = round(b["terisi_teu"] / b["kapasitas_teu"] * 100, 2) if b["kapasitas_teu"] else None
            if b["yor"] is None:
                warn("YOR blok %s tidak bisa dihitung: kapasitas tidak ada (isi \"kapasitas_blok\" di config)"
                     % b["blok"])
        tt = sum(b["terisi_teu"] for b in blok.values() if b["kapasitas_teu"])
        tk = sum(b["kapasitas_teu"] for b in blok.values())
        yor = round(tt / tk * 100, 2) if tk else None
        if total_laporan is not None and yor is not None and abs(total_laporan - yor) > 0.5:
            warn("YOR total hitungan %.2f%% berbeda dengan baris total laporan %s (%s)"
                 % (yor, total_laporan, os.path.basename(path)))
        snapshot.append({"file": os.path.basename(path), "sheet": sheet, "blok": list(blok.values()),
                         "terisi_teu": round(tt, 2), "kapasitas_teu": round(tk, 2), "yor": yor,
                         "kolom": {p: hdr[i] for p, i in peta.items()}})
    nilai = [s["yor"] for s in snapshot if s["yor"] is not None]
    return {"snapshot": snapshot, "yor_rata2": round(sum(nilai) / len(nilai), 2) if nilai else None}


# ------------------------------------------------------------------ Dwelling Time

def hitung_dt(sumber, cfg, mulai, sampai):
    batas = float(cfg.get("batas_long_stay_hari", 3))
    data = collections.OrderedDict()  # no petikemas + waktu masuk -> baris (hapus duplikat antar file)
    kolom = {}
    for path, sheet, rows, (awal, hdr, peta) in sumber:
        kolom[os.path.basename(path)] = {p: hdr[i] for p, i in peta.items()}
        for row in rows[awal:]:
            def ambil(p):
                return row[peta[p]] if p in peta and peta[p] < len(row) else None
            no = str(ambil("no_cont") or "").strip().upper().replace(" ", "")
            t_in, t_out = waktu(ambil("masuk")), waktu(ambil("keluar"))
            if not no or not t_in:
                continue
            data[(no, t_in)] = {
                "no": no, "masuk": t_in, "keluar": t_out, "teu": teu_ukuran(ambil("ukuran")) or 1.0,
                "ukuran": str(ambil("ukuran") or "").strip(), "fe": fe_nilai(ambil("fe")),
                "kategori": kategori_nilai(ambil("kategori"), ambil("via_masuk"), ambil("via_keluar")),
            }
    semua = list(data.values())
    if not semua:
        warn("Tidak ada baris petikemas dengan waktu masuk di Terminal in/out")
    if sampai is None:
        sampai = max([r["keluar"] or r["masuk"] for r in semua] or [dt.datetime.now()])
    if mulai is None:
        mulai = min([r["keluar"] for r in semua if r["keluar"]] or [sampai])

    keluar = []
    for r in semua:
        if r["keluar"] and mulai <= r["keluar"] <= sampai:
            if r["keluar"] < r["masuk"]:
                warn("Petikemas %s: waktu keluar sebelum masuk, dilewati" % r["no"])
                continue
            r["dt_hari"] = (r["keluar"] - r["masuk"]).total_seconds() / 86400.0
            keluar.append(r)

    def ringkas(rs):
        v = sorted(r["dt_hari"] for r in rs)
        if not v:
            return None
        return {"box": len(v), "teu": sum(r["teu"] for r in rs), "dt_rata2_hari": round(sum(v) / len(v), 2),
                "dt_median_hari": round(statistics.median(v), 2), "dt_maks_hari": round(v[-1], 2),
                "sebaran": {"<=1 hari": sum(1 for x in v if x <= 1), "1-3 hari": sum(1 for x in v if 1 < x <= 3),
                            "3-7 hari": sum(1 for x in v if 3 < x <= 7), ">7 hari": sum(1 for x in v if x > 7)}}

    grup = collections.OrderedDict()
    for kat in ("IMPORT", "EXPORT", "TRANSHIPMENT"):
        for fe in ("FULL", "EMPTY", "?"):
            rs = [r for r in keluar if r["kategori"] == kat and r["fe"] == fe]
            if rs:
                grup["%s %s" % (kat, fe if fe != "?" else "(F/E tidak terbaca)")] = ringkas(rs)
    for kat in sorted({r["kategori"] for r in keluar} - {"IMPORT", "EXPORT", "TRANSHIPMENT"}):
        grup[kat] = ringkas([r for r in keluar if r["kategori"] == kat])
    per_kat = collections.OrderedDict((k, ringkas([r for r in keluar if r["kategori"] == k]))
                                      for k in ("IMPORT", "EXPORT", "TRANSHIPMENT")
                                      if any(r["kategori"] == k for r in keluar))
    if keluar and all(r["kategori"] == "LAINNYA" for r in keluar):
        warn("Kategori Import/Export tidak terbaca (tidak ada kolom kategori/via): DT hanya total")
    if keluar and all(r["fe"] == "?" for r in keluar):
        warn("Kolom Full/Empty tidak terbaca: DT tidak dipisah Full/Empty")

    stok = [r for r in semua if r["masuk"] <= sampai and (not r["keluar"] or r["keluar"] > sampai)]
    for r in stok:
        r["umur_hari"] = (sampai - r["masuk"]).total_seconds() / 86400.0
    long_stay = sorted([r for r in stok if r["umur_hari"] > batas], key=lambda r: -r["umur_hari"])
    return {
        "periode": [mulai, sampai], "kolom": kolom, "total": ringkas(keluar), "per_kategori": per_kat,
        "per_grup": grup, "detail": keluar, "stok_akhir": {"box": len(stok), "teu": sum(r["teu"] for r in stok)},
        "long_stay": long_stay, "batas_long_stay_hari": batas,
    }


# ------------------------------------------------------------------ keluaran

def fmt(x, nd=2):
    return ("%.*f" % (nd, x)).replace(".", ",") if isinstance(x, (int, float)) else "-"


def tulis_excel(out, yor, dwell):
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    wb = openpyxl.Workbook()
    tebal, isi = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="2F75B5")

    def judul(ws, kolom):
        ws.append(kolom)
        for c in ws[ws.max_row]:
            c.font, c.fill, c.alignment = tebal, isi, Alignment(horizontal="center", wrap_text=True)

    ws = wb.active
    ws.title = "Ringkasan"
    ws.append(["RINGKASAN YOR DAN DWELLING TIME"])
    ws["A1"].font = Font(bold=True, size=14)
    if yor:
        ws.append([])
        ws.append(["YOR (Container yard blok summary)"])
        ws.cell(ws.max_row, 1).font = Font(bold=True)
        ws.append(["File (snapshot)", "YOR %", "TEU terisi", "Kapasitas TEU"])
        for s in yor["snapshot"]:
            ws.append([s["file"], s["yor"], s["terisi_teu"], s["kapasitas_teu"]])
        if len(yor["snapshot"]) > 1:
            ws.append(["Rata-rata %d snapshot" % len(yor["snapshot"]), yor["yor_rata2"]])
    if dwell and dwell["total"]:
        ws.append([])
        ws.append(["Dwelling Time (Terminal in/out), periode %s s.d. %s" % (
            dwell["periode"][0].strftime("%d-%m-%Y %H:%M"), dwell["periode"][1].strftime("%d-%m-%Y %H:%M"))])
        ws.cell(ws.max_row, 1).font = Font(bold=True)
        ws.append(["Kelompok", "Box", "TEU", "DT rata-rata (hari)", "Median", "Maks"])
        ws.append(["TOTAL", dwell["total"]["box"], dwell["total"]["teu"], dwell["total"]["dt_rata2_hari"],
                   dwell["total"]["dt_median_hari"], dwell["total"]["dt_maks_hari"]])
        for k, v in list(dwell["per_kategori"].items()) + list(dwell["per_grup"].items()):
            ws.append([k, v["box"], v["teu"], v["dt_rata2_hari"], v["dt_median_hari"], v["dt_maks_hari"]])
        ws.append([])
        ws.append(["Stok di lapangan pada akhir periode", dwell["stok_akhir"]["box"], dwell["stok_akhir"]["teu"]])
        ws.append(["Long stay (> %s hari)" % fmt(dwell["batas_long_stay_hari"], 0), len(dwell["long_stay"])])
    ws.column_dimensions["A"].width = 46
    for c in "BCDEFG":
        ws.column_dimensions[c].width = 16

    if yor:
        ws = wb.create_sheet("YOR per Blok")
        judul(ws, ["File", "Blok", "TEU terisi", "Kapasitas TEU", "Box", "YOR %"])
        for s in yor["snapshot"]:
            for b in s["blok"]:
                ws.append([s["file"], b["blok"], round(b["terisi_teu"], 2), round(b["kapasitas_teu"], 2),
                           b["box"] or None, b["yor"]])
            ws.append([s["file"], "TOTAL", s["terisi_teu"], s["kapasitas_teu"], None, s["yor"]])
            ws.cell(ws.max_row, 2).font = Font(bold=True)
        for c, w in zip("ABCDEF", (30, 14, 14, 14, 10, 10)):
            ws.column_dimensions[c].width = w
    if dwell:
        ws = wb.create_sheet("Detail DT")
        judul(ws, ["No Petikemas", "Ukuran", "TEU", "F/E", "Kategori", "Masuk", "Keluar", "DT (hari)"])
        for r in sorted(dwell["detail"], key=lambda r: r["keluar"]):
            ws.append([r["no"], r["ukuran"], r["teu"], r["fe"], r["kategori"], r["masuk"], r["keluar"],
                       round(r["dt_hari"], 2)])
        ws = wb.create_sheet("Long Stay")
        judul(ws, ["No Petikemas", "Ukuran", "F/E", "Kategori", "Masuk", "Umur (hari)"])
        for r in dwell["long_stay"]:
            ws.append([r["no"], r["ukuran"], r["fe"], r["kategori"], r["masuk"], round(r["umur_hari"], 2)])
        for name in ("Detail DT", "Long Stay"):
            for c in "ABCDEFGH":
                wb[name].column_dimensions[c].width = 18
            for row in wb[name].iter_rows(min_row=2):
                for c in row:
                    if isinstance(c.value, dt.datetime):
                        c.number_format = "dd-mm-yyyy hh:mm"
    for w in wb.worksheets:  # cetak: landscape, muat satu halaman lebar
        w.page_setup.orientation = "landscape"
        w.sheet_properties.pageSetUpPr.fitToPage = True
        w.page_setup.fitToWidth, w.page_setup.fitToHeight = 1, 0
    wb.save(out)


def teks_ringkasan(yor, dwell):
    baris = []
    if yor:
        for s in yor["snapshot"]:
            baris.append("YOR %s: %s%% (%s / %s TEU)" % (s["file"], fmt(s["yor"]), fmt(s["terisi_teu"], 0),
                                                         fmt(s["kapasitas_teu"], 0)))
            top = sorted([b for b in s["blok"] if b["yor"] is not None], key=lambda b: -b["yor"])[:5]
            if top:
                baris.append("  blok terpadat: " + ", ".join("%s %s%%" % (b["blok"], fmt(b["yor"], 1)) for b in top))
        if len(yor["snapshot"]) > 1:
            baris.append("YOR rata-rata periode: %s%%" % fmt(yor["yor_rata2"]))
    if dwell and dwell["total"]:
        t = dwell["total"]
        baris.append("Dwelling Time %s s.d. %s: %s hari (%d box keluar)" % (
            dwell["periode"][0].strftime("%d-%m-%Y %H:%M"), dwell["periode"][1].strftime("%d-%m-%Y %H:%M"),
            fmt(t["dt_rata2_hari"]), t["box"]))
        for k, v in dwell["per_grup"].items():
            baris.append("  %-28s %s hari (%d box)" % (k, fmt(v["dt_rata2_hari"]), v["box"]))
        baris.append("Stok akhir periode: %d box / %s TEU; long stay > %s hari: %d box" % (
            dwell["stok_akhir"]["box"], fmt(dwell["stok_akhir"]["teu"], 0), fmt(dwell["batas_long_stay_hari"], 0),
            len(dwell["long_stay"])))
    return "\n".join(baris)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--sumber", nargs="+", required=True,
                    help="file/folder export: Container yard blok summary dan/atau Terminal in/out")
    ap.add_argument("--mulai", help="awal periode DT 'YYYY-MM-DD HH:MM' (default: keluar paling awal)")
    ap.add_argument("--sampai", help="akhir periode DT 'YYYY-MM-DD HH:MM' (default: data terakhir)")
    ap.add_argument("--config", help="JSON: kapasitas_blok, blok_dikecualikan, batas_long_stay_hari, kolom")
    ap.add_argument("--out", help="file .xlsx hasil (default: HASIL_YOR_DT.xlsx di folder kerja)")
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

    src = {"yor": [], "inout": []}
    for p in paths:
        hasil = kenali(p, cfg)
        if not hasil:
            warn("File %s tidak dikenali sebagai Container yard blok summary atau Terminal in/out; "
                 "jalankan --periksa dan isi \"kolom\" di config" % os.path.basename(p))
        for jenis, sheet, rows, h in hasil:
            src[jenis].append((p, sheet, rows, h))

    if a.periksa:
        for p in paths:
            for sheet, rows in baca_lembar(p):
                print("== %s [%s]" % (os.path.basename(p), sheet))
                for r in rows[:12]:
                    print("   ", [c for c in r if c not in (None, "")][:20])
        for jenis, lst in src.items():
            for p, sheet, rows, (awal, hdr, peta) in lst:
                print("-> %s [%s] dikenali sebagai %s; kolom: %s" % (
                    os.path.basename(p), sheet, jenis, json.dumps({k: hdr[i] for k, i in peta.items()},
                                                                   ensure_ascii=False)))
        return 0

    def jam(s):
        if not s:
            return None
        t = waktu(s)
        if not t:
            raise SystemExit("Format waktu tidak dikenali: %r" % s)
        return t

    yor = hitung_yor(src["yor"], cfg) if src["yor"] else None
    dwell = hitung_dt(src["inout"], cfg, jam(a.mulai), jam(a.sampai)) if src["inout"] else None
    if not yor:
        warn("Container yard blok summary tidak dilampirkan: YOR tidak dihitung")
    if not dwell:
        warn("Terminal in/out tidak dilampirkan: Dwelling Time tidak dihitung")

    out = a.out or "HASIL_YOR_DT.xlsx"
    if yor or dwell:
        tulis_excel(out, yor, dwell)
    teks = teks_ringkasan(yor, dwell)
    print(teks)
    ring = {
        "output": os.path.abspath(out) if (yor or dwell) else None,
        "yor": yor and {"rata2": yor["yor_rata2"], "snapshot": yor["snapshot"]},
        "dwelling_time": dwell and {k: dwell[k] for k in ("periode", "total", "per_kategori", "per_grup",
                                                          "stok_akhir", "batas_long_stay_hari", "kolom")},
        "long_stay": dwell and [{"no": r["no"], "masuk": r["masuk"], "umur_hari": round(r["umur_hari"], 2),
                                 "kategori": r["kategori"], "fe": r["fe"]} for r in dwell["long_stay"]],
        "teks": teks, "peringatan": PERINGATAN,
    }
    if a.json_ringkasan:
        with open(a.json_ringkasan, "w", encoding="utf-8") as f:
            json.dump(ring, f, ensure_ascii=False, indent=2, default=str)
    return 0


if __name__ == "__main__":
    sys.exit(main())
