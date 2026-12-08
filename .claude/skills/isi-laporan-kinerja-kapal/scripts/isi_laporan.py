#!/usr/bin/env python3
"""Isi template "Laporan Kinerja Kapal" (.xlsm) dari export TOS.

Sumber:
  * Vessel Operation Report (.xlsx): waktu sandar/kerja, crane, QC/Vessel stoppage
  * Vessel Working List (.xlsx): daftar container per crane + Complete Date

Contoh:
  python3 isi_laporan.py --template template.xlsm \
      --sumber "01.xlsx" "01. MERATUS CILEGON.xlsx" \
      --ata "2026-11-30 10:00" --out hasil.xlsm

Yang diisi: sheet Input Data (I-IV + produktivitas per jam), Summary_NOT_IT
kolom C, dan Vessel_Information!DK8 (draf analisis). Sheet Performance_Crane
diisi oleh macro MULAI2 setelah file dibuka di Excel.
"""

import argparse
import collections
import datetime as dt
import json
import math
import os
import re
import sys
import warnings

warnings.filterwarnings("ignore")

import openpyxl  # noqa: E402

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from xlsx_xml import Workbook, num_to_col, excel_serial  # noqa: E402
import macro_sim  # noqa: E402

PERINGATAN = []

# Kode operator (kolom OPR di Vessel Working List) -> nama di sheet "Master agen".
# Bisa ditambah/ditimpa lewat "operator_ke_agen" di config.json.
OPERATOR_KE_AGEN = {
    "MRT": "MERATUS LINE, PT",
    "SPL": "SALAM PACIFIC INDONESIA LINES, PT",
    "TNT": "TANTO INTIM LINE, PT",
    "ICL": "INDO CONTAINER LINES, PT",
    "PAN": "PELAYARAN NUSANTARA PANURJWAN, PT",
    "CTP": "CARAKA TIRTA PERKASA, PT",
    "TMS": "TEMAS SHIPPING, PT",
}


def warn(msg):
    PERINGATAN.append(msg)


# ---------------------------------------------------------------- util

def parse_time(v):
    if v is None or v == "":
        return None
    if isinstance(v, dt.datetime):
        return v.replace(second=0, microsecond=0)
    s = str(v).strip()
    for fmt in ("%Y-%m-%d %H:%M", "%Y-%m-%d %H:%M:%S", "%d-%m-%Y %H:%M",
                "%d/%m/%Y %H:%M", "%d-%m-%y %H:%M"):
        try:
            return dt.datetime.strptime(s, fmt)
        except ValueError:
            pass
    return None


def norm(s):
    return re.sub(r"\s+", " ", str(s or "")).strip().lower()


def fmt_jam(minutes):
    return ("%.1f" % (minutes / 60.0)).replace(".", ",")


def fmt_t(t):
    return t.strftime("%d-%m-%Y %H:%M") if t else "-"


# ---------------------------------------------------------------- sumber

def rows_of(ws):
    """Baris -> list nilai tidak kosong (urut kolom)."""
    out = []
    for row in ws.iter_rows(values_only=True):
        vals = [v for v in row if v is not None and str(v).strip() != ""]
        out.append(vals)
    return out


def open_source(path):
    # Export TOS sering menulis <dimension> yang salah, jadi jangan read_only.
    return openpyxl.load_workbook(path, data_only=True)


def pdftotext_layout(path):
    """pdftotext -layout (poppler). None jika program tidak ada (mis. di Windows)."""
    import subprocess
    try:
        return subprocess.run(["pdftotext", "-layout", path, "-"], check=True,
                              capture_output=True, text=True).stdout
    except (OSError, subprocess.CalledProcessError):
        return None


def pypdf_layout(path):
    """Pengganti pdftotext tanpa program luar. Diuji: Vessel Voyage identik (100 kapal)."""
    import pypdf
    return "\n".join(pg.extract_text(extraction_mode="layout") or "" for pg in pypdf.PdfReader(path).pages)


def chars_layout(path, colw=2.0, rowtol=1.6):
    """Susun ulang teks dari posisi tiap operasi teks (internal layout pypdf). PDF Manning
    menaruh tiap huruf terpisah sehingga layout bawaan pypdf menggeser kolom; cara ini diuji
    identik dengan pdftotext untuk semua berth di contoh Manning (pypdf 6.17 dan 7.2).
    Hanya memakai pustaka pure Python, sehingga lolos Smart App Control Windows."""
    import pypdf
    from pypdf.generic import ContentStream
    from pypdf._text_extraction._layout_mode import _fixed_width_page as F
    from pypdf._text_extraction._layout_mode._text_state_manager import TextStateManager
    out = []
    for pg in pypdf.PdfReader(path).pages:
        fonts = pg._layout_mode_fonts()
        contents = pg.get("/Contents")
        if contents is None:
            out.append(""); continue
        ops = iter(ContentStream(contents.get_object(), pg.pdf, "bytes").operations)
        mgr, tjs = TextStateManager(), []
        for operands, op in ops:
            if op in (b"BT", b"q"):
                tjs += F.recurse_to_target_op(ops, mgr, b"ET" if op == b"BT" else b"Q", fonts, True)[1]
            elif op == b"Tf":
                if hasattr(F, "set_font_operation"): F.set_font_operation(mgr, fonts, operands)
                else: mgr.set_font(F.resolve_font(fonts, operands[0]), operands[1])
            else:
                mgr.set_state_param(op, operands)
        runs = sorted(((-t.ty * (-1 if t.flip_vertical else 1), t.tx, t.displaced_tx, t.text)
                       for t in tjs if t.text and not t.rotated), key=lambda r: (r[0], r[1]))
        rows = []
        for r in runs:
            if rows and abs(r[0] - rows[-1][0]) <= rowtol: rows[-1][1].append(r)
            else: rows.append([r[0], [r]])
        for _, rs in rows:
            rs.sort(key=lambda r: r[1]); line, prev = "", None
            for _, x0, x1, txt in rs:
                txt = txt.replace("\n", " ")
                if prev is not None and x0 - prev <= 1.0: line += txt
                else:
                    pos = int(round(x0 / colw))
                    line += " " * max(pos - len(line), 2 if prev is not None else 0) + txt
                prev = x1
            out.append(line.rstrip())
        out.append("")
    return "\n".join(out)


def pdf_text(path, kind=None):
    txt = pdftotext_layout(path)
    if txt is not None:
        return txt
    try:
        if kind == "manning":
            try:
                return chars_layout(path)
            except Exception as e:  # noqa: BLE001  (internal pypdf berubah)
                warn("Pembacaan presisi PDF Manning gagal (%s); memakai layout pypdf biasa, "
                     "cek jumlah RTG." % e)
        return pypdf_layout(path)
    except Exception as e:  # noqa: BLE001
        warn("PDF %s tidak bisa dibaca (pasang: pip install pypdf): %s" % (path, e))
        return ""


def detect_sources(paths):
    found_all = {}
    for p in paths:
        found = None
        if p.lower().endswith(".pdf"):
            txt = pdf_text(p)
            if "VESSEL VOYAGE" in txt:
                found = "voyage"
            elif "MANNING" in txt.upper() and "DEPLOYMENT" in txt.upper():
                found = "manning"
                if pdftotext_layout(p) is None:
                    txt = pdf_text(p, kind="manning")
            if found == "manning":
                found_all.setdefault("manning", []).append((p, txt))
            elif found:  # boleh banyak PDF Vessel Voyage
                found_all.setdefault(found, []).append((p, txt))
        else:
            wb = open_source(p)
            for ws in wb.worksheets:
                for i, vals in enumerate(rows_of(ws)):
                    if i > 6:
                        break
                    txt = " ".join(str(v) for v in vals)
                    if "Vessel Operation Report" in txt:
                        found = "report"
                    if "Complete Date" in vals and "PlanType" in vals:
                        found = "worklist"
                    if "opr.voyage" in [re.sub(r"\s+", "", str(v)).lower() for v in vals]:
                        found = "voyage_xlsx"
                if found:
                    break
            wb.close()
            if found:
                if found in found_all and found in ("report", "worklist"):
                    raise SystemExit("Ada lebih dari satu %s di sumber (%s dan %s). Proses satu kapal "
                                     "per kali." % ({"report": "Vessel Operation Report",
                                                      "worklist": "Vessel Working List"}[found],
                                                     os.path.basename(found_all[found]),
                                                     os.path.basename(p)))
                if found == "voyage_xlsx":
                    found_all.setdefault(found, []).append(p)
                else:
                    found_all[found] = p
        if not found:
            warn("File %s tidak dikenali (bukan Vessel Operation Report / Vessel Working List / "
                 "Vessel Voyage / Manning & Deployment)" % p)
    return found_all


def kenali_xlsx(path):
    """Untuk proses banyak kapal: ('report', kode voyage), ('worklist', kode voyage dari
    kolom Carrier), ('voyage_xlsx', None), atau (None, None)."""
    wb = open_source(path)
    kind = None
    try:
        for ws in wb.worksheets:
            for i, vals in enumerate(rows_of(ws)):
                if i > 6:
                    break
                txt = " ".join(str(v) for v in vals)
                if "Vessel Operation Report" in txt:
                    kind = "report"
                elif "Complete Date" in vals and "PlanType" in vals:
                    kind = "worklist"
                elif "opr.voyage" in [re.sub(r"\s+", "", str(v)).lower() for v in vals]:
                    kind = "voyage_xlsx"
                if kind:
                    break
            if kind:
                break
        if kind == "worklist":
            ws = wb.worksheets[0]
            it = ws.iter_rows(values_only=True)
            header = [str(h).strip() if h is not None else "" for h in next(it)]
            if "Carrier" in header:
                ci = header.index("Carrier")
                kode = most_common(str(r[ci]).strip() for r in it if r and len(r) > ci and r[ci])
                return kind, kode
            return kind, None
    finally:
        wb.close()
    if kind == "report":
        return kind, parse_report(path).get("voyage_code")
    return kind, None


def split_opr_voyage(raw):
    """'BJ596S/2026 / BJ596S/2026' -> ('BJ596S', 'BJ596S'); '29/2026 / 29/2026' -> ('29/2026', '29/2026').

    Kolom OPR. Voyage berisi "voyage in / voyage out". Untuk kode berhuruf (BJ596S, KN315S)
    akhiran /tahun dibuang, mengikuti koreksi pengguna (MERATUS CILEGON: BJ596S).
    Teks dari PDF bisa terpotong ke beberapa baris, jadi spasi dibuang lalu dicari titik
    potong '/' yang membuat kedua sisi sama (sisi kanan boleh terpotong)."""
    if not raw:
        return None, None
    raw = re.sub(r"OPR\.|Voyage", "", str(raw)).strip()
    sep = re.search(r"\s/\s*|\s*/\s", raw)
    if sep:
        left, right = raw[:sep.start()].strip(), raw[sep.end():].strip()
    else:
        t = re.sub(r"\s+", "", raw).strip("/")
        cuts = [k for k, ch in enumerate(t) if ch == "/"]
        pick = None
        for k in cuts:  # 1) kedua sisi sama persis
            if t[:k] == t[k + 1:]:
                pick = k
                break
        if pick is None:  # 2) sisi kanan terpotong (PDF)
            for k in cuts:
                l, r = t[:k], t[k + 1:]
                if r and l.startswith(r) and len(l) - len(r) <= 3:
                    pick = k
                    break
        if pick is None and cuts:  # 3) potong di '/' tengah
            pick = cuts[len(cuts) // 2]
        if pick is None:
            left = right = t
        else:
            left, right = t[:pick], t[pick + 1:]
    if right and left.startswith(right) and len(right) < len(left):
        right = left  # sisi kanan terpotong di PDF

    def clean(v):
        v = (v or "").strip().strip("/").strip()
        m = re.fullmatch(r"([A-Za-z0-9-]*[A-Za-z][A-Za-z0-9-]*)/(\d{2,4})", v)
        return m.group(1) if m else (v or None)
    return clean(left), clean(right) or clean(left)


def parse_voyage_pdf(txt, voyage_code):
    """Baris Vessel Voyage untuk kode voyage TOS (mis. MGON-0002) -> ATA dan OPR. Voyage."""
    lines = txt.splitlines()
    for i, line in enumerate(lines):
        if not re.search(r"\b%s\b" % re.escape(voyage_code), line):
            continue
        times = re.findall(r"\d{4}-\d{2}-\d{2} \d{2}:\d{2}", line)
        out = {"ata": parse_time(times[0]) if times else None}
        # kolom OPR. Voyage: tepat setelah kode voyage s/d kolom OPR (kode operator 2-4 huruf)
        start = line.index(voyage_code) + len(voyage_code)
        m = re.search(r"\s([A-Z]{2,4})\s{2,}", line[start:])
        width = m.start() + 1 if m and m.start() > 0 else 14
        # baris pecahan milik kapal ini: dalam blok tanpa baris kosong, dan lebih dekat ke
        # baris kapal ini daripada ke baris kapal lain (kapal bisa berdempetan)
        lo = i
        while lo > 0 and lines[lo - 1].strip() and i - lo < 3:
            lo -= 1
        hi = i
        while hi + 1 < len(lines) and lines[hi + 1].strip() and hi - i < 3:
            hi += 1
        mains = [k for k in range(max(0, i - 6), min(len(lines), i + 7))
                 if re.search(r"\b[A-Z0-9]{4}-\d{4}\b", lines[k])]
        frags = []
        for k in range(lo, hi + 1):
            if k != i and re.search(r"\b[A-Z0-9]{4}-\d{4}\b", lines[k]):
                continue
            if min(mains, key=lambda m: (abs(m - k), m != i)) != i:
                continue
            if re.search(r"Calling|Position|Bitt|Alongside", lines[k]):
                continue
            frags.append(lines[k][start:start + width])
        raw = "".join(f.strip() for f in frags if f.strip())
        out["opr_voyage_raw"] = raw
        out["voyage_in"], out["voyage_out"] = split_opr_voyage(raw)
        return out
    warn("Kode voyage %s tidak ditemukan di PDF Vessel Voyage" % voyage_code)
    return {}


def parse_voyage_xlsx(path, voyage_code):
    """Export Excel Vessel Voyage (kolom Voyage, OPR. Voyage, ATA(ETA))."""
    wb = open_source(path)
    for ws in wb.worksheets:
        header = None
        for row in ws.iter_rows(values_only=True):
            keys = [re.sub(r"\s+", "", str(v or "")).lower() for v in row]
            if header is None:
                if "opr.voyage" in keys:
                    header = keys
                continue
            get = lambda k: row[header.index(k)] if k in header and header.index(k) < len(row) else None  # noqa: E731
            if str(get("voyage") or "").strip() != voyage_code:
                continue
            raw = get("opr.voyage")
            vin, vout = split_opr_voyage(raw)
            ata = get("ata(eta)") or get("ata")
            return {"ata": parse_time(ata), "opr_voyage_raw": raw, "voyage_in": vin, "voyage_out": vout}
    warn("Kode voyage %s tidak ditemukan di Excel Vessel Voyage" % voyage_code)
    return {}


BULAN_ID = {"JANUARI": 1, "FEBRUARI": 2, "MARET": 3, "APRIL": 4, "MEI": 5, "JUNI": 6, "JULI": 7,
            "AGUSTUS": 8, "SEPTEMBER": 9, "OKTOBER": 10, "NOVEMBER": 11, "DESEMBER": 12}


def parse_shift(text):
    """'SELASA, 01 DESEMBER 2026 JAM 08:00 - 16:00' -> (mulai, selesai) atau (None, None)."""
    m = re.search(r"(\d{1,2})\s+([A-Z]+)\s+(\d{4})\s+JAM\s+(\d{1,2})[:.](\d{2})\s*-\s*(\d{1,2})[:.](\d{2})",
                  (text or "").upper())
    if not m or m.group(2) not in BULAN_ID:
        return None, None
    d = dt.datetime(int(m.group(3)), BULAN_ID[m.group(2)], int(m.group(1)))
    mulai = d + dt.timedelta(hours=int(m.group(4)), minutes=int(m.group(5)))
    selesai = d + dt.timedelta(hours=int(m.group(6)), minutes=int(m.group(7)))
    if selesai <= mulai:
        selesai += dt.timedelta(days=1)
    return mulai, selesai


def extract_manning(txt, vessel_name):
    """Blok BERTH yang memuat kapal di satu PDF Manning -> data mentah alat, atau None."""
    lines = txt.splitlines()
    starts = [i for i, l in enumerate(lines) if re.search(r"\bBERTH \d+\b", l)
              and "ALLOCATION" not in l]
    ends = [i for i, l in enumerate(lines) if "YARD OPERATION" in l]
    for k, st in enumerate(starts):
        en = starts[k + 1] if k + 1 < len(starts) else (min([e for e in ends if e > st] or [len(lines)]))
        block = lines[st:en]
        if not any(vessel_name.upper() in l.upper() and "VESSEL NAME" in l.upper() for l in block):
            continue
        shift = next((l.strip() for l in lines[:6] if "JAM" in l.upper()), "")
        units = collections.OrderedDict()
        for l in block:
            for m in re.finditer(r"\b(E-RTG|RTG|RMGC|RS|SL)\s+(\d+)\s{2,}(\S[^\n]*?)(?=\s{2,}|$)", l):
                units[(m.group(1), m.group(2))] = m.group(3).strip().upper()
        mulai, selesai = parse_shift(shift)
        return {"berth": re.search(r"BERTH (\d+)", lines[st]).group(1), "shift": shift,
                "mulai": mulai, "selesai": selesai, "units": units,
                "hts": re.findall(r"\d+\.\s*HT\s*(\d+)", "\n".join(block))}
    return None


def combine_manning(parts, vessel_name):
    """Gabungkan alat lapangan dari beberapa shift: alat yang beroperasi di shift mana pun
    dihitung; breakdown hanya jika tidak pernah beroperasi di shift yang dipakai."""
    ops, bds, hts, berths = collections.OrderedDict(), collections.OrderedDict(), [], []
    for p in parts:
        for key, op in p["units"].items():
            (bds if op == "BREAKDOWN" else ops)[key] = True
        hts += [h for h in p["hts"] if h not in hts]
        if p["berth"] not in berths:
            berths.append(p["berth"])

    def ok(kind):
        return sorted({n for (k2, n) in ops if k2 == kind}, key=int)

    def bd(kind):
        return sorted({n for (k2, n) in bds if k2 == kind and (k2, n) not in ops}, key=int)

    alat = []
    rtg, rtg_bd = ok("RTG"), bd("RTG")
    if rtg or rtg_bd:
        ket = "RTG " + ",".join(rtg)
        if rtg_bd:
            ket += " (RTG %s breakdown)" % (" & ".join(", ".join(rtg_bd).rsplit(", ", 1)))
        alat.append({"jenis": "RTG", "jumlah": len(rtg), "keterangan": ket})
    berth = " & ".join(berths)
    if hts:
        alat.append({"jenis": "HEADTRUCK", "jumlah": len(hts),
                     "keterangan": "HT %s (Berth %s - %s)" % (", ".join(hts), berth, vessel_name)})
    sl = ok("SL")
    if sl:
        alat.append({"jenis": "SIDELOADER", "jumlah": len(sl),
                     "keterangan": ", ".join("SL " + n for n in sl)})
    rs = ok("RS")
    if rs:
        alat.append({"jenis": "RS", "jumlah": len(rs), "keterangan": ", ".join("RS " + n for n in rs)})
    ertg = ok("E-RTG")
    if ertg:
        alat.append({"jenis": "E-RTG", "jumlah": len(ertg),
                     "keterangan": "E-RTG " + ", ".join(ertg)})
    return {"alat_lapangan": alat, "berth": berth,
            "shift": "; ".join(dict.fromkeys(p["shift"] for p in parts if p["shift"]))}


def pilih_manning(manning_files, vessel_name, atb=None, atd=None):
    """Dari banyak PDF Manning, ambil shift yang memuat kapal dan beririsan dengan ATB-ATD,
    lalu gabungkan alat lapangannya. manning_files: [(nama_file, teks), ...]."""
    found = []
    for path, txt in manning_files:
        p = extract_manning(txt, vessel_name)
        if p:
            p["file"] = os.path.basename(path)
            found.append(p)
    if not found:
        warn("Kapal %s tidak ditemukan di %d PDF Manning & Deployment" % (vessel_name, len(manning_files)))
        return {}
    dipakai = found
    if atb and atd:
        dalam = [p for p in found if p["mulai"] is None
                 or (p["mulai"] < atd and p["selesai"] > atb)]
        luar = [p for p in found if p not in dalam]
        if dalam:
            dipakai = dalam
            for p in luar:
                warn("Manning %s (%s) di luar periode ATB-ATD kapal, tidak dipakai" % (p["file"], p["shift"]))
        else:
            warn("Tidak ada shift Manning yang beririsan dengan ATB-ATD; semua %d PDF yang memuat "
                 "kapal dipakai" % len(found))
    dipakai.sort(key=lambda p: p["mulai"] or dt.datetime.max)
    out = combine_manning(dipakai, vessel_name)
    out["file"] = [p["file"] for p in dipakai]
    return out


def parse_manning_pdf(txt, vessel_name):
    """Satu PDF Manning (dipakai untuk uji/kompatibilitas)."""
    p = extract_manning(txt, vessel_name)
    if not p:
        warn("Kapal %s tidak ditemukan di PDF Manning & Deployment" % vessel_name)
        return {}
    return combine_manning([p], vessel_name)


DEDUCTIONS = {"IDLE TIME": "IDLE", "NOT DURING": "NOT2", "NOT PRE": "NOT1", "NOT POST": "NOT3"}


def parse_report(path):
    wb = open_source(path)
    info = {"cranes": [], "qc_stop": [], "vessel_stop": [], "summary": {}}
    section = None
    for ws in wb.worksheets:
        for vals in rows_of(ws):
            if not vals:
                continue
            first = str(vals[0]).strip()
            joined = " ".join(str(v) for v in vals)
            m = re.match(r"^(.*?)\s*\(\s*([^)]+?)\s*\)\s*$", joined)
            if m and "name" not in info and len(vals) == 1 and parse_time(vals[0]) is None:
                info["name"] = m.group(1).strip()
                info["voyage_code"] = m.group(2).strip()
                continue
            # label waktu (bisa 2 pasang per baris)
            for i, v in enumerate(vals[:-1]):
                key = str(v).strip()
                if key in ("Berthing", "Departure", "Work Start", "Work End"):
                    info[key] = parse_time(vals[i + 1])
            if first in ("Container Summary", "Crane Productivity", "QC Stoppage", "Vessel Stoppage"):
                section = first
                continue
            if first in ("GC No.", "Start", "Print Date/Time :") or first.startswith("Print"):
                continue
            if section == "Crane Productivity" and first != "Total" and len(vals) >= 10 \
                    and parse_time(vals[1]):
                info["cranes"].append({
                    "code": first, "start": parse_time(vals[1]), "end": parse_time(vals[2]),
                    "dis": int(float(vals[7])), "load": int(float(vals[8])),
                    "shift": int(float(vals[9])),
                })
            elif section == "QC Stoppage" and len(vals) >= 5 and parse_time(vals[1]):
                ded_i = next((i for i, v in enumerate(vals) if str(v).strip() in DEDUCTIONS), None)
                if ded_i is None:
                    warn("Baris QC stoppage tanpa deduction type dilewati: %s" % vals)
                    continue
                info["qc_stop"].append({
                    "crane": first, "start": parse_time(vals[1]), "end": parse_time(vals[2]),
                    "reason": str(vals[ded_i - 1]).strip(),
                    "group": DEDUCTIONS[str(vals[ded_i]).strip()],
                    "remark": " ".join(str(v).strip() for v in vals[ded_i + 1:]) or None,
                })
            elif section == "Vessel Stoppage" and len(vals) >= 4 and parse_time(vals[0]):
                ded_i = next((i for i, v in enumerate(vals) if str(v).strip() in DEDUCTIONS), None)
                if ded_i is None:
                    continue
                info["vessel_stop"].append({
                    "crane": "KAPAL", "start": parse_time(vals[0]), "end": parse_time(vals[1]),
                    "reason": str(vals[ded_i - 1]).strip(),
                    "group": DEDUCTIONS[str(vals[ded_i]).strip()],
                    "remark": " ".join(str(v).strip() for v in vals[ded_i + 1:]) or None,
                })
    wb.close()
    for k in ("name", "Berthing", "Departure", "Work Start", "Work End"):
        if not info.get(k):
            raise SystemExit("Vessel Operation Report: '%s' tidak ditemukan" % k)
    return info


def parse_worklist(path):
    wb = open_source(path)
    ws = wb.worksheets[0]
    it = ws.iter_rows(values_only=True)
    header = [str(h).strip() if h is not None else "" for h in next(it)]
    idx = {h: i for i, h in enumerate(header)}
    moves = []
    for r in it:
        if not r or r[idx["PlanType"]] is None:
            continue
        get = lambda k: r[idx[k]] if k in idx else None  # noqa: E731
        qc = get("Act. QC") or get("QC")
        moves.append({
            "type": str(get("PlanType")).strip(),
            "iso": str(get("ISO") or "").strip(),
            "qc": str(qc).strip() if qc else None,
            "time": parse_time(get("Complete Date")),
            "pol": get("POL"), "pod": get("POD"), "opr": get("OPR"),
        })
    wb.close()
    return moves


# ---------------------------------------------------------------- master data

def load_masters(template):
    wb = openpyxl.load_workbook(template, read_only=True, data_only=True)
    m = {}
    m["alat"] = {str(r[0]).strip() for r in wb["Master Alat"].iter_rows(values_only=True) if r[0]}
    m["agen"] = [str(r[0]).strip() for r in wb["Master agen"].iter_rows(values_only=True) if r[0]]
    m["port"] = {}
    for r in wb["PORTCODE"].iter_rows(min_row=2, values_only=True):
        if r[0] and r[1]:
            m["port"].setdefault(str(r[1]).strip(), str(r[0]).strip())
    m["notit"] = []
    for r in wb["Master NOT IT"].iter_rows(values_only=True):
        if r[1] and r[3]:
            m["notit"].append({"desc": str(r[1]).strip(), "kind": str(r[2]).strip(),
                               "code": str(r[3]).strip(), "lvl": str(r[7] or "").strip()})
    m["palka"] = {}
    ws = wb["Master Kapal"]
    for r in ws.iter_rows(min_row=2, values_only=True):
        if r and len(r) > 17 and r[1]:
            m["palka"][norm(r[1])] = (r[16], r[17])
    m["summary_labels"] = [(i + 1, r[1]) for i, r in
                           enumerate(wb["Summary_NOT_IT"].iter_rows(values_only=True)) if len(r) > 1]
    wb.close()
    return m


def notit_label(e):
    return "%s - %s" % (e["code"], e["desc"])


def map_reason(reason, group, masters):
    """Teks alasan TOS + grup (IDLE/NOT1/NOT2/NOT3) -> entri Master NOT IT."""
    code_m = re.match(r"^([A-Z0-9]{4,6}?)\d*\s*:\s*(.*)$", reason)
    if code_m:
        for e in masters["notit"]:
            if reason.upper().startswith(e["code"]):
                return e
        reason = code_m.group(2)
    lvl = {"NOT1": "N1", "NOT2": "N2", "NOT3": "N3"}.get(group)
    for e in masters["notit"]:
        if norm(e["desc"]) != norm(reason):
            continue
        if group == "IDLE" and e["kind"] == "IDLE":
            return e
        if lvl and e["kind"] == "NOT" and e["code"].startswith(lvl):
            return e
    return None


# ---------------------------------------------------------------- olah data

def crane_name(code, masters, cfg):
    mapping = cfg.get("nama_crane", {})
    if code in mapping:
        return mapping[code]
    if code in masters["alat"]:
        return code
    cand = "Q" + code
    if cand in masters["alat"]:
        return cand
    warn("Crane %s tidak ada di Master Alat; nama dipakai apa adanya" % code)
    return code


def hourly_buckets(commence, complete):
    """Sama dengan rumus L33/M33 di template: commence -> jam bulat berikutnya, dst."""
    out = []
    start = commence
    while start is not None and len(out) < 168:
        end = start.replace(minute=0) + dt.timedelta(hours=1)
        out.append((start, end))
        if end >= complete:
            break
        start = end
    return out


def bucket_index(buckets, t):
    if t < buckets[0][1]:
        return 0
    for i, (a, b) in enumerate(buckets):
        if a <= t < b:
            return i
    return len(buckets) - 1


def teus_formula(moves):
    n20 = sum(1 for m in moves if m["iso"][:1] == "2")
    n40 = len(moves) - n20
    return "=%d*1+%d*2" % (n20, n40)


def most_common(values):
    c = collections.Counter(v for v in values if v)
    return c.most_common(1)[0][0] if c else None


def build_analysis(rows):
    by = collections.defaultdict(lambda: [0, collections.Counter()])
    for r in rows:
        mins = (r["end"] - r["start"]).total_seconds() / 60
        desc = r["entry"]["desc"] if r["entry"] else r["reason"]
        key = (r["group"], re.sub(r"\s+", " ", desc).strip())
        by[key][0] += mins
        if r.get("remark"):
            by[key][1][r["remark"]] += mins
    notd = sorted([(k[1], v) for k, v in by.items() if k[0] == "NOT2"], key=lambda x: -x[1][0])
    idle = sorted([(k[1], v) for k, v in by.items() if k[0] == "IDLE"], key=lambda x: -x[1][0])
    vessel = sorted([(k[1], v) for k, v in by.items() if k[0] in ("NOT1", "NOT3")],
                    key=lambda x: -x[1][0])
    parts = []
    if notd:
        d, (m, rem) = notd[0]
        txt = "Hambatan terbesar adalah %s (NOT During) %s jam" % (d, fmt_jam(m))
        if rem:
            txt += ", berupa %s" % ", ".join(k.lower() for k, _ in rem.most_common(2))
        parts.append(txt + ".")
    if idle:
        d, (m, rem) = idle[0]
        txt = "Idle tertinggi adalah %s %s jam" % (d, fmt_jam(m))
        if len(idle) > 1:
            d2, (m2, rem2) = idle[1]
            txt += ", ditambah %s %s jam" % (d2, fmt_jam(m2))
            rem = rem + rem2
        if rem:
            txt += ", terutama karena %s" % ", ".join(k for k, _ in rem.most_common(3))
        parts.append(txt + ".")
    others = [(d, v[0]) for d, v in idle[2:5]] + [(d, v[0]) for d, v in vessel[:2]]
    others = [o for o in sorted(others, key=lambda x: -x[1]) if o[1] > 0][:4]
    if others:
        parts.append("Hambatan lain: " + ", ".join("%s %s jam" % (d.lower(), fmt_jam(m))
                                                   for d, m in others) + ".")
    return " ".join(parts)


# ---------------------------------------------------------------- utama

def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--template", required=True, help="template .xlsm kosong")
    ap.add_argument("--sumber", nargs="+", required=True,
                    help="Vessel Operation Report & Vessel Working List (.xlsx), opsional PDF Vessel Voyage & Manning Deployment; urutan bebas")
    ap.add_argument("--out", required=True, help="file hasil .xlsm, atau folder (nama file dibuat otomatis)")
    ap.add_argument("--config", help="JSON opsional (lihat config.contoh.json)")
    ap.add_argument("--ata", help="ATA, format 'YYYY-MM-DD HH:MM' (tidak ada di export TOS)")
    ap.add_argument("--voyage", help="voyage in/out, mis. 'BJ596S' (default dari kolom OPR. Voyage di Vessel Voyage)")
    ap.add_argument("--shipping-line", help="nama shipping line sesuai Master agen")
    ap.add_argument("--analisis", help="teks remarks Vessel_Information!DK8 (default: draf otomatis)")
    ap.add_argument("--json-ringkasan", help="tulis ringkasan hasil ke file JSON")
    ap.add_argument("--tanpa-macro", action="store_true",
                    help="jangan isi Performance_Crane (biarkan untuk tombol macro MULAI2 di Excel)")
    a = ap.parse_args()

    cfg = {}
    if a.config:
        with open(a.config, encoding="utf-8") as f:
            cfg = json.load(f)
    for k in ("ata", "voyage", "shipping_line", "analisis"):
        v = getattr(a, k)
        if v:
            cfg[k] = v

    src = detect_sources(a.sumber)
    if "report" not in src:
        raise SystemExit("Vessel Operation Report tidak ditemukan di --sumber")
    if "worklist" not in src:
        raise SystemExit("Vessel Working List tidak ditemukan di --sumber")
    rep = parse_report(src["report"])
    moves = parse_worklist(src["worklist"])
    masters = load_masters(a.template)
    sumber_info = {}
    vi = {}
    if rep.get("voyage_code") and (src.get("voyage_xlsx") or src.get("voyage")):
        # cari di semua file Vessel Voyage; peringatan "tidak ditemukan" hanya sekali
        n_warn = len(PERINGATAN)
        for path in src.get("voyage_xlsx", []):
            vi = dict(parse_voyage_xlsx(path, rep["voyage_code"]),
                      dari="Excel Vessel Voyage %s" % os.path.basename(path))
            if vi.get("voyage_in"):
                break
        if not vi.get("voyage_in"):
            for path, txt in src.get("voyage", []):
                vi = dict(parse_voyage_pdf(txt, rep["voyage_code"]),
                          dari="PDF Vessel Voyage %s" % os.path.basename(path))
                if vi.get("voyage_in"):
                    break
        del PERINGATAN[n_warn:]
        if not vi.get("voyage_in"):
            warn("Kode voyage %s tidak ditemukan di %d file Vessel Voyage" % (
                rep["voyage_code"], len(src.get("voyage_xlsx", [])) + len(src.get("voyage", []))))
    if vi.get("ata") and not cfg.get("ata"):
        cfg["ata"] = vi["ata"].strftime("%Y-%m-%d %H:%M")
        sumber_info["ata_dari"] = vi["dari"]
    if vi.get("voyage_in"):
        sumber_info["opr_voyage"] = "%s (%s)" % (vi.get("opr_voyage_raw"), vi["dari"])
        if not cfg.get("voyage"):
            cfg["voyage"] = vi["voyage_in"]
            cfg.setdefault("voyage_out", vi.get("voyage_out") or vi["voyage_in"])
    if "manning" in src:
        mi = pilih_manning(src["manning"], rep["name"], rep.get("Berthing"), rep.get("Departure"))
        if mi.get("alat_lapangan") and not cfg.get("alat_lapangan"):
            cfg["alat_lapangan"] = mi["alat_lapangan"]
            sumber_info["alat_lapangan_dari"] = "Manning & Deployment Berth %s, %d file (%s): %s" % (
                mi["berth"], len(mi["file"]), ", ".join(mi["file"]), mi["shift"])

    atb, atd = rep["Berthing"], rep["Departure"]
    commence, complete = rep["Work Start"], rep["Work End"]
    ata = parse_time(cfg.get("ata"))
    if cfg.get("ata") and not ata:
        raise SystemExit("Format ATA tidak dikenali: %r" % cfg["ata"])

    # ---- crane
    cranes = sorted(rep["cranes"], key=lambda c: c["start"])
    if len(cranes) > 4:
        raise SystemExit("Template hanya menampung 4 crane, sumber berisi %d" % len(cranes))
    for c in cranes:
        c["name"] = crane_name(c["code"], masters, cfg)
        cm = [m for m in moves if m["qc"] == c["code"]]
        c["moves"] = cm
        n_dis = sum(1 for m in cm if m["type"] == "DS")
        n_load = sum(1 for m in cm if m["type"] == "LD")
        if (n_dis, n_load) != (c["dis"], c["load"]):
            warn("Jumlah B/M %s beda: Working List %d/%d vs Operation Report %d/%d"
                 % (c["code"], n_dis, n_load, c["dis"], c["load"]))
    other_types = collections.Counter(m["type"] for m in moves if m["type"] not in ("DS", "LD"))
    if other_types:
        warn("PlanType lain di Working List dihitung sebagai OTH (shifting): %s" % dict(other_types))
    known = {c["code"] for c in cranes}
    stray = collections.Counter(m["qc"] for m in moves if m["qc"] not in known)
    if stray:
        warn("Container dengan crane di luar Crane Productivity diabaikan: %s" % dict(stray))

    # ---- stoppage
    by_code = {c["code"]: c for c in cranes}
    rows = []
    for s in sorted(rep["qc_stop"], key=lambda s: (
            [c["code"] for c in cranes].index(s["crane"]) if s["crane"] in by_code else 99, s["start"])):
        c = by_code.get(s["crane"])
        if not c:
            warn("Stoppage crane %s tidak ada di Crane Productivity, dilewati" % s["crane"])
            continue
        e = map_reason(s["reason"], s["group"], masters)
        if not e:
            warn("Alasan '%s' (%s) tidak ada di Master NOT IT; ditulis apa adanya"
                 % (s["reason"], s["group"]))
        # aturan validasi macro: IDLE/NOT2 harus di dalam jam kerja crane
        if s["start"] < c["start"]:
            warn("%s %s mulai %s sebelum crane mulai; disesuaikan ke %s"
                 % (c["name"], s["reason"], fmt_t(s["start"]), fmt_t(c["start"])))
            s["start"] = c["start"]
        if s["end"] > c["end"]:
            warn("%s %s selesai %s setelah crane selesai; disesuaikan ke %s"
                 % (c["name"], s["reason"], fmt_t(s["end"]), fmt_t(c["end"])))
            s["end"] = c["end"]
        if s["start"] > s["end"]:
            warn("%s %s di luar jam kerja crane, dilewati" % (c["name"], s["reason"]))
            continue
        rows.append(dict(s, entry=e, alat=c["name"]))

    # cek tumpang tindih per crane
    for c in cranes:
        rs = sorted([r for r in rows if r["alat"] == c["name"]], key=lambda r: r["start"])
        for p, q in zip(rs, rs[1:]):
            if q["start"] < p["end"]:
                warn("Tumpang tindih %s: %s %s-%s dan %s %s-%s (durasi terhitung dua kali)"
                     % (c["name"], p["reason"], p["start"].strftime("%H:%M"), p["end"].strftime("%H:%M"),
                        q["reason"], q["start"].strftime("%H:%M"), q["end"].strftime("%H:%M")))

    vessel_rows = []
    for s in rep["vessel_stop"]:
        e = map_reason(s["reason"], s["group"], masters)
        ok = (s["group"] == "NOT1" and atb <= s["start"] <= commence and s["end"] <= commence) or \
             (s["group"] == "NOT3" and complete <= s["start"] and s["end"] <= atd)
        if not ok:
            warn("Vessel stoppage %s %s s/d %s (%s) di luar periode %s, dilewati"
                 % (s["reason"], fmt_t(s["start"]), fmt_t(s["end"]), s["group"],
                    "ATB-Commence" if s["group"] == "NOT1" else "Complete-ATD"))
            continue
        vessel_rows.append(dict(s, entry=e, alat="KAPAL"))
    not3_cfg = cfg.get("not3_default", "N3EWP - Waiting Time Pilot / Tug")
    if not3_cfg and atd > complete and not any(r["group"] == "NOT3" for r in vessel_rows):
        code = not3_cfg.split(" - ")[0].strip()
        e = next((x for x in masters["notit"] if x["code"] == code), None)
        vessel_rows.append({"group": "NOT3", "reason": not3_cfg, "entry": e, "alat": "KAPAL",
                            "start": complete, "end": atd, "remark": cfg.get("not3_remark"),
                            "auto": True})
    rows += vessel_rows
    if len(rows) > 99:
        raise SystemExit("Baris NOT/IDLE (%d) melebihi kapasitas template (99)" % len(rows))

    # ---- info kapal
    name = rep["name"]
    lds = [m for m in moves if m["type"] == "LD"]
    dss = [m for m in moves if m["type"] == "DS"]
    pod_code = most_common(m["pod"] for m in lds) or most_common(m["pol"] for m in dss)
    pol_code = most_common(m["pol"] for m in lds) or most_common(m["pod"] for m in dss)
    ports = {str(m[k]) for m in moves for k in ("pol", "pod") if m[k]}
    service = cfg.get("services") or ("Domestik" if ports and all(p.startswith("ID") for p in ports)
                                      else "International")
    voyage = cfg.get("voyage")
    if not voyage:
        warn("OPR. Voyage tidak ditemukan (lampirkan Vessel Voyage PDF/Excel atau pakai --voyage); "
             "D5/D6 dikosongkan")
    shipping = cfg.get("shipping_line")
    if not shipping:
        opr = most_common(m["opr"] for m in moves)
        peta = dict(OPERATOR_KE_AGEN, **{str(k).upper(): v for k, v in
                                          (cfg.get("operator_ke_agen") or {}).items()})
        shipping = peta.get(str(opr).strip().upper()) if opr else None
        if not shipping:
            first = name.split()[0].upper()
            cands = [g for g in masters["agen"] if g.upper().split()[0] == first]
            shipping = cands[0] if len(cands) == 1 else None
        if not shipping:
            warn("Shipping line tidak diketahui (OPR %s); isi D4 manual atau pakai --shipping-line" % opr)
    elif shipping not in masters["agen"]:
        warn("Shipping line '%s' tidak ada di Master agen" % shipping)
    palka = cfg.get("tipe_palka")
    mk = masters["palka"].get(norm(name))
    if not palka and mk and mk[1]:
        palka = mk[1]
    if not ata:
        warn("ATA tidak ada di export TOS; E12 dikosongkan (pakai --ata)")

    # ---- tulis
    wb = Workbook(a.template)
    sh = wb.sheet("Input Data")
    sh.set("D3", name)
    if shipping:
        sh.set("D4", shipping)
    if voyage:
        sh.set("D5", voyage)
        sh.set("D6", cfg.get("voyage_out", voyage))
    if pod_code:
        sh.set("H4", masters["port"].get(pod_code, pod_code))
    if pol_code:
        sh.set("H5", masters["port"].get(pol_code, pol_code))
    sh.set("D9", service)
    if cfg.get("jumlah_ponton") is not None:
        sh.set("D10", cfg["jumlah_ponton"])
    if palka:
        sh.set("D11", palka)
    for r, t in ((12, ata), (13, atb), (14, commence), (15, complete), (16, atd)):
        if t:
            sh.set("D%d" % r, t)
            sh.set("E%d" % r, t)

    sh.set("E20", len(dss))
    sh.set("F20", len(lds))
    sh.set("E21", teus_formula(dss))
    sh.set("F21", teus_formula(lds))

    buckets = hourly_buckets(commence, complete)
    for i, c in enumerate(cranes):
        r = 39 + i
        sh.set("C%d" % r, c["name"])
        if i == 0 and c["start"] == commence:
            pass  # E39 sudah berisi rumus =E14
        else:
            sh.set("E%d" % r, c["start"])
        sh.set("F%d" % r, c["end"])
        n_dis = sum(1 for m in c["moves"] if m["type"] == "DS")
        n_load = sum(1 for m in c["moves"] if m["type"] == "LD")
        sh.set("L%d" % (20 + i), n_dis)
        sh.set("M%d" % (20 + i), n_load)
        counts = collections.defaultdict(lambda: [0, 0, 0])
        for m in c["moves"]:
            if not m["time"]:
                continue
            k = {"DS": 0, "LD": 1}.get(m["type"], 2)
            counts[bucket_index(buckets, m["time"])][k] += 1
        base = 14 + 4 * i  # N=14
        for b, (d, l, o) in counts.items():
            row = 33 + b
            for off, val in ((0, d), (1, l), (2, o)):
                if val:
                    sh.set("%s%d" % (num_to_col(base + off), row), val)
        c["hourly"] = [counts[b][:2] for b in range(len(buckets))]

    for i, al in enumerate(cfg.get("alat_lapangan", [])[:5]):
        r = 47 + i
        if al.get("jenis"):
            sh.set("C%d" % r, al["jenis"])
        if al.get("jumlah") is not None:
            sh.set("E%d" % r, al["jumlah"])
        if al.get("keterangan"):
            sh.set("F%d" % r, al["keterangan"])
    if not cfg.get("alat_lapangan"):
        warn("Alat lapangan (RTG/HT/SL/RS) tidak ada di export TOS; baris 47-51 tidak diisi")

    sh.set("H56", "=E14")  # NOT1 bawaan template: ATB s/d Commence
    for i, rw in enumerate(rows):
        r = 57 + i
        sh.set("C%d" % r, rw["group"])
        sh.set("D%d" % r, notit_label(rw["entry"]) if rw["entry"] else rw["reason"])
        sh.set("E%d" % r, rw["alat"])
        sh.set("G%d" % r, rw["start"])
        sh.set("H%d" % r, rw["end"])
        if rw.get("remark"):
            sh.set("J%d" % r, rw["remark"])

    # ---- Summary_NOT_IT
    all_rows = rows + [{"group": "NOT1", "start": atb, "end": commence,
                        "entry": next((x for x in masters["notit"] if x["code"] == "N1ILU"), None)}]
    mins_by_code = collections.Counter()
    for rw in all_rows:
        if rw["entry"]:
            mins_by_code[rw["entry"]["code"]] += (rw["end"] - rw["start"]).total_seconds() / 60
    ss = wb.sheet("Summary_NOT_IT")
    section = None
    summary_out = {}
    special = {"waiting truck / container (heavy traffic)": "ITWTH"}
    for rown, label in masters["summary_labels"]:
        if not isinstance(label, str) or not label.strip():
            continue
        lab = norm(label)
        if lab.startswith("not pre"):
            section = "N1"; continue
        if lab.startswith("not during"):
            section = "N2"; continue
        if lab.startswith("idle"):
            section = "IDLE"; continue
        if lab.startswith("not post"):
            section = "N3"; continue
        if section is None or ss.has_formula("C%d" % rown) or ss.has_formula("B%d" % rown):
            continue  # baris rumus (array formula) dibiarkan
        code = None
        m = re.match(r"^([A-Z0-9]{4,6})\s*-", label.strip())
        if m:
            code = m.group(1)
        elif lab in special and section == "IDLE":
            code = special[lab]
        else:
            for e in masters["notit"]:
                if norm(e["desc"]) == lab and (
                        (section == "IDLE" and e["kind"] == "IDLE") or
                        (section != "IDLE" and e["code"].startswith(section))):
                    code = e["code"]
                    break
        if not code:
            continue
        hours = mins_by_code.get(code, 0) / 60.0
        ss.set("C%d" % rown, round(hours, 10))
        if hours:
            summary_out[label.replace("\n", " ")] = round(hours, 2)

    # ---- Performance_Crane: tiruan macro MULAI2 (tidak perlu klik tombol di Excel)
    macro_info = {"dijalankan": False}
    if not a.tanpa_macro:
        S = excel_serial
        sim_cranes = [("QC%02d" % (i + 1), S(c["start"]), S(c["end"])) for i, c in enumerate(cranes)]
        code_of = {c["name"]: "QC%02d" % (i + 1) for i, c in enumerate(cranes)}
        code_of["KAPAL"] = "KAPAL"
        sim_rows = [("NOT1", "KAPAL", S(atb), S(commence))]
        sim_rows += [(rw["group"], code_of.get(rw["alat"], ""), S(rw["start"]), S(rw["end"])) for rw in rows]
        cek = macro_sim.validasi(S(atb), S(commence), S(complete), S(atd), sim_cranes, sim_rows)
        if cek != "OK":
            warn("Validasi macro gagal: %s. Performance_Crane tidak diisi; perbaiki lalu jalankan "
                 "ulang (atau klik tombol MULAI di Excel)." % cek)
        else:
            res = macro_sim.simulate(S(atb), S(atd), sim_cranes, sim_rows)
            macro_sim.apply(wb.sheet("Performance_Crane"), res)
            t = res["tot"]
            macro_info = {"dijalankan": True, "baris_per_menit": len(res["rows"]),
                          "NOT_irisan_jam": round(t["not"] / 60.0, 2),
                          "IDLE_irisan_jam": round(t["idle"] / 60.0, 2),
                          "NOT_IDLE_irisan_jam": round(t["notidle"] / 60.0, 2)}

    analysis = cfg.get("analisis") or build_analysis(rows)
    if analysis:
        wb.sheet("Vessel_Information").set("DK8", analysis)

    out = a.out
    if os.path.isdir(out):
        # pola nama template: dd-mm-yy_Laporan_Kinerja_Kapal_<Nama_Kapal>_Voyage_<vv>_.xlsm
        vv = re.sub(r"\W+", "_", (voyage or "").split("/")[0]).strip("_") or "00"
        out = os.path.join(out, "%s_Laporan_Kinerja_Kapal_%s_Voyage_%s_.xlsm" % (
            atd.strftime("%d-%m-%y"), re.sub(r"\W+", "_", name).strip("_"), vv))
    a.out = out
    wb.save(out)

    ringkasan = {
        "output": a.out,
        "kapal": name, "voyage": voyage, "shipping_line": shipping,
        "pol": masters["port"].get(pol_code, pol_code), "pod": masters["port"].get(pod_code, pod_code),
        "ATA": fmt_t(ata), "ATB": fmt_t(atb), "Commence": fmt_t(commence),
        "Complete": fmt_t(complete), "ATD": fmt_t(atd),
        "bongkar_box": len(dss), "muat_box": len(lds),
        "teus_bongkar": teus_formula(dss), "teus_muat": teus_formula(lds),
        "crane": [{"nama": c["name"], "mulai": fmt_t(c["start"]), "selesai": fmt_t(c["end"]),
                   "bongkar": c["dis"], "muat": c["load"]} for c in cranes],
        "jumlah_baris_not_idle": len(rows) + 1,
        "performance_crane": macro_info,
        "summary_not_it_jam": summary_out,
        "alat_lapangan": cfg.get("alat_lapangan", []),
        "sumber_tambahan": sumber_info,
        "analisis_DK8": analysis,
        "peringatan": PERINGATAN,
    }
    if a.json_ringkasan:
        with open(a.json_ringkasan, "w", encoding="utf-8") as f:
            json.dump(ringkasan, f, ensure_ascii=False, indent=2)
    print(json.dumps(ringkasan, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
