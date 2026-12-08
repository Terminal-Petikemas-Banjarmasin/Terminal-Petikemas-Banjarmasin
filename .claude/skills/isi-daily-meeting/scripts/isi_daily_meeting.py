#!/usr/bin/env python3
"""Isi otomatis notulen DAILY MEETING Terminal Petikemas Banjarmasin (.xlsx).

Sumber (semua opsional, jenis dikenali dari isinya, urutan bebas):
- PDF/Excel Vessel Voyage (TOS)      -> kapal per berth, kapal sebelumnya/during/sandar
- PDF Manning & Deployment (boleh banyak, dipilih shift yang memuat waktu rapat)
                                     -> Manning Deployment, BIMA, Equipment Breakdown,
                                        sisa bongkar/muat kapal during
- Vessel Operation Report (.xlsx, boleh banyak kapal)
                                     -> BSH (= GBP TOS), B/M, hambatan IDLE terbesar
- config JSON                        -> isian manual (HSSE, Yard Planning, solusi, dst.)

Contoh:
    python3 isi_daily_meeting.py --template FORMAT_DAILY_MEETING_EXCEL.xlsx \\
        --sumber voyage.pdf manning*.pdf report*.xlsx --waktu "2026-12-08 10:00" --out hasil/
"""

import argparse
import collections
import datetime as dt
import json
import math
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
SHARED = os.path.normpath(os.path.join(HERE, "..", "..", "isi-laporan-kinerja-kapal", "scripts"))
for p in (HERE, SHARED):  # paket Windows: semua script dalam satu folder
    if p not in sys.path:
        sys.path.insert(0, p)

import isi_laporan as il  # noqa: E402
from xlsx_xml import Workbook  # noqa: E402

PERINGATAN = []
MAIN_RE = re.compile(r"\b([A-Z0-9]{4}-\d{4})\b")
DT_RE = re.compile(r"\d{4}-\d{2}-\d{2} \d{2}:\d{2}")

# Label di kolom B format (dicari berdasarkan teks, bukan nomor baris)
DISKUSI = ["HSSE", "Kapal Sebelumnya", "Kapal During", "Kapal Sandar", "Yard Planning",
           "Manning Deployment", "BIMA"]
KESIMPULAN = ["Produktivitas", "Kendala Utama", "Yard Critical", "Equipment Breakdown",
              "Solusi Yard", "Solusi Operasional", "Solusi Teknis"]


def warn(msg):
    PERINGATAN.append(msg)


def fmt_dt(t):
    return t.strftime("%d/%m %H:%M") if t else "-"


def fmt_num(x, nd=2):
    return ("{:.%df}" % nd).format(x).replace(".", ",")


# ------------------------------------------------------------------ Vessel Voyage

def parse_voyage_table(txt):
    """Semua baris kapal di PDF Vessel Voyage: kode, nama, OPR, ATA/ATB/ATD, status, berth."""
    lines = txt.splitlines()
    mains = [i for i, l in enumerate(lines) if MAIN_RE.search(l) and len(DT_RE.findall(l)) >= 3]
    out = []
    for i in mains:
        line = lines[i]
        code = MAIN_RE.search(line).group(1)
        times = DT_RE.findall(line)
        t0 = line.index(times[0])
        opr = re.search(r"\s([A-Z]{2,4})\s{2,}", line[MAIN_RE.search(line).end():t0 + 1])
        n0 = MAIN_RE.search(line).end() + (opr.end(1) if opr else 0)
        win = (n0 + 1, t0)
        # baris tetangga yang lebih dekat ke baris ini daripada ke baris kapal lain
        tetangga = []
        for k in range(max(0, i - 3), min(len(lines), i + 4)):
            if k == i or not lines[k].strip() or k in mains:
                continue
            if min(mains, key=lambda m: (abs(m - k), m != i)) != i:
                continue
            if re.search(r"Calling|Position|Vessel Name|VESSEL VOYAGE", lines[k]):
                continue
            tetangga.append(k)
        parts = [(i, line[win[0]:win[1]].strip())]
        parts += [(k, lines[k][win[0]:win[1]].strip()) for k in tetangga]
        name = " ".join(sg for _, sg in sorted(parts) if sg and not DT_RE.search(sg))
        rs = line.index(times[2]) + len(times[2])
        rest = line[rs:]
        m = re.match(r"\s*([A-Za-z]+)?\s+([YN])\s+(B\d+)?", rest)
        status = [(i, (m.group(1) or "").strip())] if m else []
        if m:  # status bisa terpecah dua baris, mis. "Voyage / Canceled"
            sw = (rs, rs + m.start(2))
            status += [(k, lines[k][sw[0]:sw[1]].strip()) for k in tetangga]
        status = " ".join(sg for _, sg in sorted(status) if sg and re.fullmatch(r"[A-Za-z ]+", sg))
        if "cancel" in status.lower():
            status = "Canceled"
        out.append({
            "code": code, "name": re.sub(r"\s+", " ", name).strip(),
            "opr": opr.group(1) if opr else None,
            "ata": il.parse_time(times[0]), "atb": il.parse_time(times[1]), "atd": il.parse_time(times[2]),
            "status": status,
            "berth": (m.group(3) or "") if m else "",
        })
    return out


def angka_bm(b, m):
    """(bongkar, muat) box dari kolom Vessel Voyage Excel; None bila kosong (kapal belum selesai)."""
    try:
        return (int(b), int(m)) if b not in (None, "") and m not in (None, "") else None
    except (TypeError, ValueError):
        return None


def parse_voyage_table_xlsx(path):
    wb = il.open_source(path)
    out = []
    for ws in wb.worksheets:
        header = None
        for row in ws.iter_rows(values_only=True):
            keys = [re.sub(r"\s+", "", str(v or "")).lower() for v in row]
            if header is None:
                if "opr.voyage" in keys:
                    header = keys
                continue

            def get(*ks):
                for k in ks:
                    if k in header and header.index(k) < len(row):
                        return row[header.index(k)]
                return None
            code = str(get("voyage") or "").strip()
            if not MAIN_RE.fullmatch(code):
                continue
            out.append({
                "code": code, "name": str(get("vesselname") or "").strip(),
                "opr": str(get("opr") or "").strip() or None,
                "ata": il.parse_time(get("ata(eta)", "ata")), "atb": il.parse_time(get("atb(etb)", "atb")),
                "atd": il.parse_time(get("atd(etd)", "atd")),
                "status": str(get("callingstatus", "status") or "").strip(),
                "berth": str(get("berth") or "").strip(),
                "opr_voyage_raw": get("opr.voyage"),
                "bm": angka_bm(get("bongkar(box)"), get("muat(box)")),
            })
    wb.close()
    return out


def lengkapi_voyage(rows, sumber_voyage):
    """Tambahkan voyage OPR (BJ596S) dari parser yang sudah teruji di skill kinerja kapal."""
    for r in rows:
        if r.get("opr_voyage_raw"):
            r["voyage"] = il.split_opr_voyage(r["opr_voyage_raw"])[0]
            continue
        for _, txt in sumber_voyage:
            n = len(il.PERINGATAN)
            vi = il.parse_voyage_pdf(txt, r["code"])
            del il.PERINGATAN[n:]
            if vi.get("voyage_in"):
                r["voyage"] = vi["voyage_in"]
                break
    return rows


def label_kapal(r):
    nama = r.get("name") or r["code"]
    return "%s V.%s" % (nama, r["voyage"]) if r.get("voyage") else nama


def berth_no(b):
    m = re.search(r"(\d+)", str(b or ""))
    return int(m.group(1)) if m else None


# ------------------------------------------------------------------ Manning

def manning_info(txt):
    """Ringkasan satu PDF Manning: shift, per berth (kapal, actual/sisa B/M, ETC),
    ketidaksiapan alat, total personel, cuti/standby, dan alat yard."""
    lines = txt.splitlines()
    shift = next((l.strip() for l in lines[:6] if "JAM" in l.upper()), "")
    group = next((l.strip() for l in lines[:6] if "SHIFT" in l.upper() and "GROUP" in l.upper()), "")
    mulai, selesai = il.parse_shift(shift)
    info = {"shift": shift, "group": group, "mulai": mulai, "selesai": selesai, "berth": [],
            "breakdown": [], "total_personel": None, "cuti": [], "standby": []}

    starts = [i for i, l in enumerate(lines) if re.search(r"\bBERTH \d+\b", l) and "ALLOCATION" not in l]
    yard = next((i for i, l in enumerate(lines) if "YARD OPERATION" in l), len(lines))
    for k, st in enumerate(starts):
        en = starts[k + 1] if k + 1 < len(starts) else yard
        b = {"berth": re.search(r"BERTH (\d+)", lines[st]).group(1), "kapal": []}
        cur = None
        for l in lines[st:en]:
            m = re.search(r"VESSEL NAME(?:\s{1,40}(\S.*?))?(?=\s{3,}|$)", l)
            if m:
                cur = {"nama": (m.group(1) or "").strip(), "actual": None, "sisa": None, "etc": None}
                if cur["nama"]:
                    b["kapal"].append(cur)
                continue
            if not cur or not cur["nama"]:
                continue
            m = re.search(r"ACTUAL DISCH/LOAD\s+(\d+)\s*/\s*(\d+)", l)
            if m:
                cur["actual"] = (int(m.group(1)), int(m.group(2)))
            m = re.search(r"REMAINING DISC/LOAD\s+(\d+)\s*/\s*(\d+)", l)
            if m:
                cur["sisa"] = (int(m.group(1)), int(m.group(2)))
            m = re.search(r"ETC / ATC\s+(\d{2}/\d{2}/\d{4} \d{2}:\d{2})", l)
            if m:
                cur["etc"] = dt.datetime.strptime(m.group(1), "%d/%m/%Y %H:%M")
        info["berth"].append(b)

    bd_start = next((i for i, l in enumerate(lines) if "KETIDAKSIAPAN ALAT" in l), None)
    if bd_start is not None:
        # pemisah kolom >= 3 spasi (mode pypdf kadang memberi 2 spasi di dalam kata)
        rx = re.compile(r"^\s*(\S.*?)\s{3,}(BREAKDOWN|STANDBY|MAINTENANCE|[A-Z ]+?)\s{3,}"
                        r"(\d{2}/\d{2}/\d{4})\s*\((\d{2}:\d{2})\)\s+(\d{2}/\d{2}/\d{4})\s*\((\d{2}:\d{2})\)"
                        r"\s+(\S.*?)(?:\s{3,}(\S.*?))?(?:\s{3,}(\S.*?))?\s*$")
        for l in lines[bd_start:]:
            if "TOTAL EMPLOYEE" in l:
                break
            m = rx.match(l)
            if m:
                alat = re.sub(r"\s*-\s*", " ", m.group(1)).strip()
                info["breakdown"].append({
                    "alat": alat, "status": m.group(2).strip(),
                    "mulai": dt.datetime.strptime(m.group(3) + " " + m.group(4), "%d/%m/%Y %H:%M"),
                    "selesai": dt.datetime.strptime(m.group(5) + " " + m.group(6), "%d/%m/%Y %H:%M"),
                    "kerusakan": re.sub(r"\s+", " ", m.group(7)).strip().capitalize(),
                    "teknisi": re.sub(r"\s+", " ", m.group(8) or "").strip(),
                    "posisi": re.sub(r"\s+", " ", re.split(r"\s{3,}", (m.group(9) or "").strip())[0])})
    m = re.search(r"TOTAL EMPLOYEE ON DUTY\s+(\d+)", txt)
    if m:
        info["total_personel"] = int(m.group(1))

    cuti_start = next((i for i, l in enumerate(lines) if "PLAN TO PERMIT/LEAVE" in l), None)
    if cuti_start is not None:
        for l in lines[cuti_start + 1:cuti_start + 15]:
            if "KETIDAKSIAPAN" in l:
                break
            m = re.match(r"^\s*(\S.*?)\s{3,}(\S.*?)\s{3,}(\d{2}/\d{2}/\d{4})\s+(\d{2}/\d{2}/\d{4})\s+(\S.*?)"
                         r"(?:\s{3,}(\S.*?)\s{3,}(\S.*?)\s{3,}(\S.*?))?\s*$", l)
            if m:
                rapi = lambda x: re.sub(r"\s+", " ", x).strip().title()  # noqa: E731
                info["cuti"].append("%s (%s, %s)" % (rapi(m.group(1)), rapi(m.group(2)),
                                                    m.group(5).strip()))
                if m.group(6):
                    info["standby"].append("%s (%s)" % (rapi(m.group(6)), rapi(m.group(7))))
    return info


def pilih_shift(mannings, waktu, maks_jam=24):
    """Shift yang memuat waktu rapat; kalau tidak ada, shift terakhir sebelum rapat.
    Manning yang selisihnya lebih dari `maks_jam` dari rapat tidak dipakai: alat breakdown dan sisa
    B/M hari lain menyesatkan, lebih baik kosong dengan peringatan."""
    if not mannings:
        return None
    dalam = [m for m in mannings if m["info"]["mulai"] and m["info"]["mulai"] <= waktu < m["info"]["selesai"]]
    if dalam:
        return dalam[0]
    sebelum = [m for m in mannings if m["info"]["mulai"] and m["info"]["mulai"] <= waktu]
    if sebelum:
        m = max(sebelum, key=lambda m: m["info"]["mulai"])
        jeda = waktu - m["info"]["selesai"]
        if jeda > dt.timedelta(hours=maks_jam):
            warn("PDF Manning terbaru (%s) selesai %d jam sebelum rapat: TIDAK dipakai; lampirkan Manning "
                 "shift yang sedang berjalan" % (m["info"]["shift"], jeda.total_seconds() // 3600))
            return None
        if jeda > dt.timedelta(hours=8):
            warn("PDF Manning terbaru (%s) sudah lewat lebih dari 8 jam sebelum rapat; lampirkan Manning "
                 "shift yang sedang berjalan" % m["info"]["shift"])
        return m
    sesudah = [m for m in mannings if m["info"]["mulai"]]
    if sesudah:
        m = min(sesudah, key=lambda m: m["info"]["mulai"])
        if m["info"]["mulai"] - waktu > dt.timedelta(hours=8):
            warn("PDF Manning paling awal (%s) dimulai setelah rapat: TIDAK dipakai" % m["info"]["shift"])
            return None
        warn("Tidak ada PDF Manning dengan shift sebelum waktu rapat; dipakai %s" % m["info"]["shift"])
        return m
    warn("Shift di PDF Manning tidak terbaca; dipakai %s" % mannings[0]["file"])
    return mannings[0]


def waktu_export_xlsx(path):
    """Waktu file Excel dibuat (docProps/core.xml dcterms:created, UTC) dalam WITA (UTC+8)."""
    try:
        import zipfile
        with zipfile.ZipFile(path) as z:
            core = z.read("docProps/core.xml").decode("utf-8", "replace")
        m = re.search(r"<dcterms:created[^>]*>(\d{4}-\d\d-\d\dT\d\d:\d\d)(:\d\d)?(Z?)", core)
        if not m:
            return None
        t = dt.datetime.strptime(m.group(1), "%Y-%m-%dT%H:%M")
        return t + dt.timedelta(hours=8) if m.group(3) else t
    except Exception:  # noqa: BLE001
        return None


def waktu_export_pdf(path):
    """Waktu file PDF dibuat (metadata CreationDate dari JasperReports TOS), jam lokal."""
    try:
        from pypdf import PdfReader
        d = (PdfReader(path).metadata or {}).get("/CreationDate") or ""
        m = re.match(r"D:(\d{12})", str(d))
        return dt.datetime.strptime(m.group(1), "%Y%m%d%H%M") if m else None
    except Exception:  # noqa: BLE001
        return None


# ------------------------------------------------------------------ Operation Report

def report_metrics(path):
    """parse_report + GBP/NBP, Gross Berthing Time, Total Working Time dari sheet."""
    rep = il.parse_report(path)
    wb = il.open_source(path)
    ws = wb.worksheets[0]
    met = {}
    for vals in il.rows_of(ws):
        vals = [v for v in vals if v not in (None, "")]
        for j, v in enumerate(vals[:-1]):
            k = str(v).strip()
            if k in ("GBP", "NBP", "Gross Berthing Time", "Total Working Time"):
                met[k] = vals[j + 1]
    wb.close()
    for k in ("GBP", "NBP"):
        try:
            met[k] = float(str(met.get(k)).replace(",", "."))
        except (TypeError, ValueError):
            met[k] = None
    rep["metrics"] = met
    rep["bongkar"] = sum(c["dis"] for c in rep["cranes"])
    rep["muat"] = sum(c["load"] for c in rep["cranes"])
    rep["file"] = os.path.basename(path)
    return rep


def bsh(rep, cfg=None):
    """BSH = GBP Operation Report (box per jam berthing), sesuai keputusan terakhir pengguna.
    Bisa diganti ke NBP lewat config "bsh_dari": "NBP"."""
    if not rep:
        return None
    return rep["metrics"].get((cfg or {}).get("bsh_dari", "GBP"))


def bsh_voyage(v, cfg=None):
    """GBP dari Vessel Voyage Excel: (bongkar + muat) box / jam ATB-ATD. Sama dengan GBP
    Operation Report (MERATUS CILEGON: 579 box / 21,08 jam = 27,46). Tidak untuk NBP."""
    if (cfg or {}).get("bsh_dari", "GBP") != "GBP" or not v.get("bm") or not (v["atb"] and v["atd"]):
        return None
    jam = (v["atd"] - v["atb"]).total_seconds() / 3600
    return sum(v["bm"]) / jam if jam > 0 else None


def hambatan(rep, top=3, grup=("IDLE", "NOT2")):
    """Hambatan terbesar per alasan (jam crane); bawaan IDLE dan NOT DURING."""
    tot = collections.OrderedDict()
    rem = {}
    for s in rep["qc_stop"]:
        if s["group"] not in grup:
            continue
        r = re.sub(r"\s+", " ", s["reason"]).strip()
        tot[r] = tot.get(r, 0) + (s["end"] - s["start"]).total_seconds() / 3600.0
        if s.get("remark") and r not in rem:
            rem[r] = re.sub(r"\s+", " ", str(s["remark"])).strip()
    return [(r, h, rem.get(r)) for r, h in sorted(tot.items(), key=lambda x: -x[1])[:top]]


# ------------------------------------------------------------------ deteksi sumber

def detect(paths):
    src = {"voyage_pdf": [], "voyage_xlsx": [], "manning": [], "report": []}
    for p in paths:
        low = p.lower()
        if low.endswith(".pdf"):
            txt = il.pdf_text(p)
            if "VESSEL VOYAGE" in txt:
                src["voyage_pdf"].append((p, txt))
            elif "MANNING" in txt.upper() and "DEPLOYMENT" in txt.upper():
                if il.pdftotext_layout(p) is None:
                    txt = il.pdf_text(p, kind="manning")
                src["manning"].append((p, txt))
            else:
                warn("PDF %s tidak dikenali" % os.path.basename(p))
        elif low.endswith((".xlsx", ".xlsm")):
            kind, _ = il.kenali_xlsx(p)
            if kind == "report":
                src["report"].append(p)
            elif kind == "voyage_xlsx":
                src["voyage_xlsx"].append(p)
            elif kind == "worklist":
                pass  # tidak dipakai untuk daily meeting
            else:
                warn("File %s tidak dikenali" % os.path.basename(p))
    return src


# ------------------------------------------------------------------ penyusunan teks

def susun(waktu, voyages, manning, reports, cfg):
    teks = {k: "" for k in DISKUSI + KESIMPULAN}
    voyages = [v for v in voyages if (v.get("status") or "").lower() != "canceled"]
    rep_by_code = {r["voyage_code"]: r for r in reports}
    vby = {v["code"]: v for v in voyages}
    awal = waktu - dt.timedelta(hours=cfg.get("jam_ke_belakang", 24))
    akhir = waktu + dt.timedelta(hours=cfg.get("jam_ke_depan", 24))

    def status(v):
        """Status kapal pada jam rapat (aturan pengguna: Departure = kapal sebelumnya, Working =
        kapal during, Planned = kapal selanjutnya). Vessel Voyage menyimpan status saat diexport;
        bila rapat lebih awal dari export (uji tanggal lalu), status diturunkan dari ATB/ATD aktual,
        sehingga hasilnya sama dengan status yang tercatat bila export dilakukan pada jam rapat."""
        s_ = (v.get("status") or "").lower()
        if s_ in ("departure", ""):
            if v["atd"] and v["atd"] <= waktu:
                return "departure"
            return "working" if v["atb"] and v["atb"] <= waktu else "planned"
        if s_ == "working":
            return "working" if v["atb"] and v["atb"] <= waktu else "planned"
        return s_  # planned / arrival

    during = [v for v in voyages if status(v) == "working"]
    sebelumnya = [v for v in voyages if status(v) == "departure" and awal <= v["atd"] <= waktu]
    # kapal selanjutnya: Planned/Arrival dengan ETB s.d. 24 jam ke depan; yang ETB-nya sudah lewat
    # (terlambat, belum sandar) tetap dimasukkan selama belum lewat 24 jam
    sandar = [v for v in voyages if status(v) in ("planned", "arrival") and v["atb"] and awal <= v["atb"] <= akhir]
    for v in voyages:
        v["status_rapat"] = status(v)
    # Operation Report kapal yang tidak ada di Vessel Voyage: anggap kapal sebelumnya
    for code, r in rep_by_code.items():
        if code not in vby and r.get("Departure") and r["Departure"] <= waktu:
            sebelumnya.append({"code": code, "name": r["name"], "atb": r.get("Berthing"),
                               "atd": r.get("Departure"), "berth": "", "status": "Departure"})

    # sisa B/M dari Manning (cocokkan nama kapal)
    mkap = []
    if manning:
        for b in manning["info"]["berth"]:
            for k in b["kapal"]:
                mkap.append(k)

    def manning_kapal(v):
        nm = (v.get("name") or "").upper()
        for k in mkap:
            if nm and nm in k["nama"].upper():
                return k
        return None

    # --- Kapal Sebelumnya + Produktivitas + Kendala Utama
    kal, prod, kendala = [], [], collections.OrderedDict()
    for v in sorted(sebelumnya, key=lambda v: v["atd"] or dt.datetime.min):
        r = rep_by_code.get(v["code"])
        s = "%s (%s) ATB %s - ATD %s" % (label_kapal(v), v.get("berth") or "-", fmt_dt(v["atb"]), fmt_dt(v["atd"]))
        if r:
            s += ", B/M %d/%d box" % (r["bongkar"], r["muat"])
            if bsh(r, cfg):
                s += ", BSH %s" % fmt_num(bsh(r, cfg))
                prod.append("%s BSH %s" % (label_kapal(v), fmt_num(bsh(r, cfg))))
            hb = hambatan(r)
            if hb:
                s += "; hambatan: " + ", ".join("%s %s jam" % (h[0], fmt_num(h[1], 1)) for h in hb)
            for reason, jam, remark in hambatan(r, top=10, grup=("IDLE",)):
                kendala.setdefault(reason, [0.0, []])
                kendala[reason][0] += jam
                if remark and remark not in kendala[reason][1]:
                    kendala[reason][1].append(remark)
        elif v.get("bm"):
            s += ", B/M %d/%d box" % v["bm"]
            nilai = bsh_voyage(v, cfg)
            if nilai:
                s += ", BSH %s" % fmt_num(nilai)
                prod.append("%s BSH %s" % (label_kapal(v), fmt_num(nilai)))
            warn("Operation Report %s (%s) tidak dilampirkan: B/M dan BSH dari Vessel Voyage, hambatan "
                 "kapal ini kosong" % (label_kapal(v), v["code"]))
        else:
            warn("Operation Report %s (%s) tidak dilampirkan: BSH dan hambatan kapal sebelumnya kosong"
                 % (label_kapal(v), v["code"]))
        kal.append(s)
    teks["Kapal Sebelumnya"] = "; ".join(kal) if kal else "-"

    # --- Kapal During
    dur = []
    for v in sorted(during, key=lambda v: berth_no(v.get("berth")) or 99):
        s = "%s (%s) ATB %s, ETD %s" % (label_kapal(v), v.get("berth") or "-", fmt_dt(v["atb"]), fmt_dt(v["atd"]))
        mk = manning_kapal(v)
        if mk and mk.get("sisa"):
            s += ", sisa B/M %d/%d" % mk["sisa"]
            if mk.get("actual"):
                s += " (realisasi %d/%d)" % mk["actual"]
        r = rep_by_code.get(v["code"])
        if bsh(r, cfg):
            s += ", BSH %s" % fmt_num(bsh(r, cfg))
            prod.append("%s (during) BSH %s" % (label_kapal(v), fmt_num(bsh(r, cfg))))
        if r:
            for reason, jam, remark in hambatan(r, top=10, grup=("IDLE",)):
                kendala.setdefault(reason, [0.0, []])
                kendala[reason][0] += jam
                if remark and remark not in kendala[reason][1]:
                    kendala[reason][1].append(remark)
        dur.append(s)
    teks["Kapal During"] = "; ".join(dur) if dur else "-"

    # --- Kapal Sandar
    teks["Kapal Sandar"] = "; ".join(
        "%s (%s) %s %s, ETB %s" % (label_kapal(v), v.get("berth") or "-",
                                   "tiba" if v["status_rapat"] == "arrival" else "ETA", fmt_dt(v["ata"]),
                                   fmt_dt(v["atb"]))
        for v in sorted(sandar, key=lambda v: v["atb"])) or "-"

    teks["Produktivitas"] = "; ".join(prod)
    if kendala:
        top = sorted(kendala.items(), key=lambda x: -x[1][0])[:3]
        teks["Kendala Utama"] = "; ".join(
            "%s %s jam%s" % (r, fmt_num(j[0], 1), " (%s)" % ", ".join(j[1][:2]) if j[1] else "")
            for r, j in top)

    # --- Manning, BIMA, Equipment Breakdown
    if manning:
        inf = manning["info"]
        units = collections.OrderedDict()
        for b in inf["berth"]:
            for k in b["kapal"]:
                part = il.extract_manning(manning["txt"], k["nama"])
                if part:
                    for key, op in part["units"].items():
                        units.setdefault(key, op)
        ops = collections.defaultdict(list)
        bds = collections.defaultdict(list)
        for (jenis, no), op in units.items():
            (bds if op == "BREAKDOWN" else ops)[jenis].append(no)
        alat = ", ".join("%s %d unit" % (j, len(ops[j])) for j in ("RTG", "E-RTG", "SL", "RS") if ops.get(j))
        s = "%s" % (inf["group"] or "")
        s = (s + " " if s else "") + "(%s)" % inf["shift"] if inf["shift"] else s
        bag = []
        if inf["total_personel"]:
            bag.append("%d personel on duty" % inf["total_personel"])
        if alat:
            bag.append("alat beroperasi: " + alat)
        if bds:
            bag.append("breakdown: " + ", ".join("%s %s" % (j, " & ".join(sorted(n, key=int)))
                                                 for j, n in bds.items()))
        if inf["cuti"]:
            bag.append("cuti/off: " + "; ".join(inf["cuti"]))
        if inf["standby"]:
            bag.append("standby: " + "; ".join(inf["standby"]))
        teks["Manning Deployment"] = (s + ": " if s else "") + ", ".join(bag)

        bd = [b for b in inf["breakdown"] if b["mulai"] <= waktu]
        if len(bd) != len(inf["breakdown"]):
            bd = inf["breakdown"]  # tetap laporkan semua yang tercantum di Manning
        bima = [b for b in bd if "BIMA" in b["teknisi"].upper()]
        teks["BIMA"] = "; ".join("%s %s (sejak %s, target %s)" % (b["alat"], b["kerusakan"].lower(),
                                                                   fmt_dt(b["mulai"]), fmt_dt(b["selesai"]))
                                 for b in bima) or "-"
        per = collections.OrderedDict()
        for b in bd:
            jenis, no = (b["alat"].split(" ", 1) + [""])[:2]
            per.setdefault(jenis, []).append(no)
        teks["Equipment Breakdown"] = ("%d unit: " % len(bd) + "; ".join(
            "%s %s" % (j, ", ".join(n)) for j, n in per.items())) if bd else "Nihil"

    # --- isian manual dari config menimpa / melengkapi
    for k, v in (cfg.get("isian") or {}).items():
        if k not in teks:
            warn("Isian config %r tidak dikenal (pilihan: %s)" % (k, ", ".join(teks)))
            continue
        if v is None:
            continue
        if isinstance(v, dict):  # {"tambah": "..."} -> ditambahkan di belakang teks otomatis
            if v.get("tambah"):
                teks[k] = (teks[k] + "; " if teks[k] and teks[k] != "-" else "") + v["tambah"]
        else:
            teks[k] = str(v)
    for k in ("HSSE", "Yard Planning", "Yard Critical", "Solusi Yard", "Solusi Operasional", "Solusi Teknis"):
        if not teks[k]:
            warn("'%s' tidak ada sumber datanya di TOS; isi lewat config (\"isian\") atau manual di Excel" % k)
    return teks, {"sebelumnya": sebelumnya, "during": during, "sandar": sandar}


# ------------------------------------------------------------------ tulis Excel

def baris_judul(ws_values, judul):
    for ref, v in ws_values.items():
        if ref.startswith("B") and isinstance(v, str) and v.strip().upper().startswith(judul):
            return int(ref[1:])
    return None


def cari_label(ws_values, label, mulai=0):
    """Baris di kolom B (di bawah baris `mulai`) yang berisi label, mis. 'HSSE:'.
    Label peserta di atas (mis. 'Yard Planning') tidak ikut karena dibatasi `mulai`."""
    cocok = []
    for ref, v in ws_values.items():
        if not ref.startswith("B") or not isinstance(v, str):
            continue
        r = int(ref[1:])
        teks = v.strip().lower()
        if r > mulai and (teks.rstrip(":").strip() == label.lower() or teks.startswith(label.lower() + ":")):
            cocok.append(r)
    return min(cocok) if cocok else None


def tinggi_baris(teks, lebar=95, per_baris=16, minimum=30):  # font 12 pt: ±16 pt per baris
    n = sum(max(1, math.ceil(len(p) / float(lebar))) for p in teks.split("\n"))
    return max(minimum, round(n * per_baris + 8, 1))


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--template", required=True, help="FORMAT_DAILY_MEETING_EXCEL.xlsx")
    ap.add_argument("--sumber", nargs="*", default=[], help="Vessel Voyage, Manning, Operation Report")
    ap.add_argument("--waktu", help="waktu rapat 'YYYY-MM-DD HH:MM' (default: hari ini jam di config atau 10:00)")
    ap.add_argument("--out", required=True, help="file .xlsx atau folder")
    ap.add_argument("--config", help="JSON isian manual (lihat config.contoh.json)")
    ap.add_argument("--json-ringkasan")
    a = ap.parse_args()

    cfg = {}
    if a.config:
        with open(a.config, encoding="utf-8") as f:
            cfg = json.load(f)
    if a.waktu:
        waktu = il.parse_time(a.waktu)
        if not waktu:
            raise SystemExit("Format --waktu tidak dikenali: %r" % a.waktu)
    else:
        jam = cfg.get("jam_rapat", "10:00")
        waktu = dt.datetime.combine(dt.date.today(), dt.datetime.strptime(jam, "%H:%M").time())

    paths = []
    for p in a.sumber:
        if os.path.isdir(p):
            for root, _, names in os.walk(p):
                paths += [os.path.join(root, n) for n in sorted(names) if not n.startswith("~$")]
        else:
            paths.append(p)
    paths = [p for p in paths if os.path.abspath(p) != os.path.abspath(a.template)
             and p.lower().endswith((".pdf", ".xlsx", ".xlsm"))]
    src = detect(paths)

    voyages = []
    for path, txt in src["voyage_pdf"]:
        voyages += parse_voyage_table(txt)
    for path in src["voyage_xlsx"]:
        voyages += parse_voyage_table_xlsx(path)
    uniq = collections.OrderedDict()
    for v in voyages:
        uniq[v["code"]] = v  # file terakhir menimpa
    voyages = lengkapi_voyage(list(uniq.values()), src["voyage_pdf"])
    if not voyages:
        warn("Vessel Voyage tidak dilampirkan: daftar kapal per berth, sebelumnya, during, dan sandar kosong")
    ekspor = [w for w in (waktu_export_pdf(p) for p, _ in src["voyage_pdf"]) if w]
    ekspor += [w for w in (waktu_export_xlsx(p) for p in src["voyage_xlsx"]) if w]
    if voyages and not [v for v in voyages if (v.get("status") or "").lower() in ("planned", "arrival")]:
        warn("Vessel Voyage tidak memuat kapal berstatus Planned/Arrival: cek kapal Planned langsung di "
             "TOSNOS (export Vessel Voyage dengan status Planned); Kapal Sandar sementara hanya dari kapal "
             "yang sandar setelah jam rapat")
    if ekspor and waktu - max(ekspor) > dt.timedelta(hours=6):
        warn("Vessel Voyage diexport %s, %d jam sebelum rapat: status Working/Planned dan ETB/ETD belum "
             "terbaru, jadi kapal during/sandar bisa keliru; export ulang Vessel Voyage menjelang rapat"
             % (max(ekspor).strftime("%d-%m-%Y %H:%M"), (waktu - max(ekspor)).total_seconds() // 3600))

    mannings = [{"file": os.path.basename(p), "txt": t, "info": manning_info(t)} for p, t in src["manning"]]
    manning = pilih_shift(mannings, waktu)
    if not mannings:
        warn("PDF Manning & Deployment tidak dilampirkan: Manning Deployment, BIMA, dan Equipment Breakdown kosong")

    reports = []
    for p in src["report"]:
        try:
            reports.append(report_metrics(p))
        except Exception as e:  # noqa: BLE001
            warn("Operation Report %s gagal dibaca: %s" % (os.path.basename(p), e))

    teks, grup = susun(waktu, voyages, manning, reports, cfg)

    # --- tulis
    import openpyxl
    vals = {}
    wb_ro = openpyxl.load_workbook(a.template, read_only=True)
    ws_ro = wb_ro.worksheets[0]
    sheet_name = ws_ro.title
    for row in ws_ro.iter_rows():
        for c in row:
            if getattr(c, "value", None) is not None and hasattr(c, "coordinate"):
                vals[c.coordinate] = c.value
    wb_ro.close()

    wb = Workbook(a.template)
    nama_baru = "TGL %s JAM %s" % (waktu.strftime("%d%m%Y"), waktu.strftime("%H.%M"))
    if nama_baru != sheet_name:
        wb.rename_sheet(sheet_name, nama_baru)
    ws = wb.sheet(nama_baru)

    def setv(ref, v):
        ws.set(ref, v)
        vals[ref] = v

    setv("C4", "%s/%s" % (waktu.strftime("%d-%m-%Y"), waktu.strftime("%H.%M")))
    if cfg.get("lokasi"):
        setv("C5", cfg["lokasi"])
    if cfg.get("pemimpin_rapat"):
        setv("C6", cfg["pemimpin_rapat"])
    else:
        warn("Meeting leader (C6) belum diisi; isi \"pemimpin_rapat\" di config atau manual")

    # Baris BERTH (C8:C10) = slot kapal yang sandar saat rapat, BUKAN berth tetap 1/3/4.
    # Label format hanya contoh: data TOS Nov-Des 2026 tidak pernah lebih dari 3 kapal sandar
    # bersamaan, dengan kode berth apa saja (B1-B4, kadang dua kapal sama-sama di B3).
    # Kapal diurutkan menurut berth lalu ATB dan labelnya ditulis ulang sesuai berth sebenarnya;
    # slot sisa diisi berth yang kosong (diutamakan label asli format) dengan "-".
    rep_by_code = {r["voyage_code"]: r for r in reports}
    berth_rows = [r for r in range(8, 12) if isinstance(vals.get("C%d" % r), str)
                  and re.match(r"\s*BERTH\b", vals["C%d" % r], re.I)]
    kapal_sandar = sorted(grup["during"], key=lambda v: (berth_no(v.get("berth")) or 99,
                                                         v["atb"] or dt.datetime.min))
    slot = [[v] for v in kapal_sandar]
    if len(slot) > len(berth_rows) and berth_rows:
        lebih = slot[len(berth_rows) - 1:]
        slot = slot[:len(berth_rows) - 1] + [[v for s_ in lebih for v in s_]]
        warn("Ada %d kapal sandar saat rapat, format hanya punya %d baris BERTH: baris terakhir berisi %s"
             % (len(kapal_sandar), len(berth_rows), " / ".join(label_kapal(v) for v in slot[-1])))
    terpakai = {berth_no(v.get("berth")) for v in kapal_sandar}
    asli = [berth_no(vals["C%d" % r]) for r in berth_rows]
    kosong = [n for n in asli if n and n not in terpakai] + [n for n in (1, 2, 3, 4) if n not in terpakai
                                                              and n not in asli]
    while len(slot) < len(berth_rows):
        slot.append([] if not kosong else [{"_kosong": kosong.pop(0)}])
    slot.sort(key=lambda s_: (berth_no(s_[0].get("berth")) if s_ and "_kosong" not in s_[0]
                              else (s_[0]["_kosong"] if s_ else 99)) or 99)

    berth_isi = []
    for r, kap in zip(berth_rows, slot):
        if kap and "_kosong" in kap[0]:
            setv("C%d" % r, "BERTH %d" % kap[0]["_kosong"])
            setv("D%d" % r, "-")
            setv("E%d" % r, "BSH WORKING  -")
            berth_isi.append({"label": "BERTH %d" % kap[0]["_kosong"], "kapal": [], "bsh": []})
            continue
        nos = []
        for v in kap:
            n = berth_no(v.get("berth"))
            if n not in nos:
                nos.append(n)
        label = "BERTH " + (" / ".join(str(n) for n in nos if n) or "-")
        setv("C%d" % r, label)
        setv("D%d" % r, " / ".join(label_kapal(v) for v in kap) if kap else "-")
        nilai_bsh = []
        for v in kap:
            rp = rep_by_code.get(v["code"])
            if bsh(rp, cfg):
                nilai_bsh.append(fmt_num(bsh(rp, cfg)))
            else:
                warn("BSH WORKING %s (%s): Operation Report kapal ini belum dilampirkan" % (label, label_kapal(v)))
        setv("E%d" % r, "BSH WORKING  %s" % (" / ".join(nilai_bsh) if nilai_bsh else "-"))
        berth_isi.append({"label": label, "kapal": [label_kapal(v) for v in kap], "bsh": nilai_bsh})

    # checkbox dokumen (kolom F): otomatis dicentang bila dokumennya dilampirkan
    dok_auto = {"Berth Allocation Map": bool(voyages), "Manning & Deployment": bool(manning),
                "Kesiapan Alat": bool(manning), "Kesiapan Alat PT BIMA": bool(manning), "Notulen": True}
    dok_cfg = cfg.get("dokumen") or {}
    dok_hasil = {}
    for r in range(13, 30):
        e = vals.get("E%d" % r)
        if not isinstance(e, str) or not isinstance(vals.get("F%d" % r), bool):
            continue
        nama = e.strip()
        cek = dok_cfg.get(nama, dok_auto.get(nama, False))
        setv("F%d" % r, bool(cek))
        dok_hasil[nama] = bool(cek)

    r_disk = baris_judul(vals, "DISCUSSION") or 0
    r_kes = baris_judul(vals, "CONCLUSION") or r_disk
    for label in DISKUSI + KESIMPULAN:
        r = cari_label(vals, label, r_disk if label in DISKUSI else r_kes)
        if r is None:
            warn("Label '%s:' tidak ditemukan di kolom B format" % label)
            continue
        isi = teks.get(label) or ""
        txt = "%s: %s" % (label, isi) if isi else "%s:" % label
        setv("B%d" % r, txt)
        ws.set_row_height(r, tinggi_baris(txt))

    out = a.out
    if os.path.isdir(out) or out.endswith(("/", "\\")):
        os.makedirs(out, exist_ok=True)
        out = os.path.join(out, "DAILY_MEETING_TGL_%s_JAM_%s.xlsx" % (waktu.strftime("%d%m%Y"), waktu.strftime("%H.%M")))
    wb.save(out)

    ring = {
        "output": os.path.abspath(out), "waktu_rapat": waktu.strftime("%Y-%m-%d %H:%M"), "sheet": nama_baru,
        "manning_dipakai": manning["file"] + " (" + manning["info"]["shift"] + ")" if manning else None,
        "berth": berth_isi, "dokumen": dok_hasil, "teks": teks,
        "jumlah": {k: len(v) for k, v in grup.items()},
        "operation_report": [r["file"] for r in reports],
        "peringatan": PERINGATAN + il.PERINGATAN,
    }
    print(json.dumps(ring, ensure_ascii=False, indent=2, default=str))
    if a.json_ringkasan:
        with open(a.json_ringkasan, "w", encoding="utf-8") as f:
            json.dump(ring, f, ensure_ascii=False, indent=2, default=str)


if __name__ == "__main__":
    main()
