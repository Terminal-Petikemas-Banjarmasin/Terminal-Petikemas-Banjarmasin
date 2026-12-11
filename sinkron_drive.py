#!/usr/bin/env python3
"""Sinkronisasi otomatis website Terminal Petikemas Banjarmasin dari Google Drive.

Sumber: Drive Laporankinerjakapal/desember 2026
  - file rekap "12-2026 Laporan Kinerja Seluruh Kapal (Desember).xlsx"
  - folder "kapal" berisi laporan per kapal .xlsm (semua file)

Yang diperbarui lokal (folder skrip ini):
  data.json   baris kunjungan Desember (m=12) + penyebab henti Desember,
              baris Januari-November dipertahankan persis
  kapal.json  detail per kapal Desember dari .xlsm (crane, event NOT/IDLE,
              produksi per jam, alat lapangan), entri lama dipertahankan
  index.html  ringkasan "Update Desember 2026 sementara" + angka Desember
              di bagian analisis manajemen dihitung ulang
  analisis-manajemen.html  angka Desember/sisa RKAP yang sama dihitung ulang
  simulasi.html  skenario Desember (waiting/BT/putaran/kapal) dihitung ulang
  direksi.html  angka kapal Desember/RKAP dihitung ulang (YOR, dwelling, dan
              kapal Working adalah snapshot TOS manual, tidak disentuh)
  kapal.html  catatan update Desember
  README.md   baris ringkasan data
  sw.js       versi cache dinaikkan bila data berubah

Skrip TIDAK mempublish ke GitHub. Ia mencetak daftar file yang berubah
(publish list) untuk diupload oleh agen cron / parent.

Deteksi perubahan: state di sinkron-state.json (id + modifiedTime + size +
md5 file rekap & semua .xlsm). Bila sama persis, keluar dengan
"TIDAK ADA PERUBAHAN" dan tidak mengubah apa pun.

Pemakaian:  python3 sinkron_drive.py [--force]
"""
import ast
import hashlib
import json
import re
import subprocess
import sys
import warnings
from datetime import datetime, timedelta, timezone
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

warnings.filterwarnings("ignore")

BASE = Path(__file__).resolve().parent
CACHE = BASE / ".cache-drive"
STATE = BASE / "sinkron-state.json"
GWS = "/opt/hatch/bin/hatch_gws_cli"
ROOT_ID = "1BPA90LAF8-y44lsYsuE9v-ur8MQRTMBd"        # Laporankinerjakapal
DESEMBER_ID = "1H0JsCBK5qDik28UXsIc08XIhowmbAgK3"    # desember 2026
RECAP_PREFIX = "12-2026 Laporan Kinerja Seluruh Kapal (Desember)"
TEUS_JAN_NOV_RES = 545992.5   # TEUs resmi form input Jan-Nov (bukan jumlah per kapal)
RKAP_2026 = 589966
RKAP_DESEMBER = 50510
WITA = timezone(timedelta(hours=8))  # Asia/Makassar, zona waktu terminal
BLN = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli",
       "Agustus", "September", "Oktober", "November", "Desember"]
LINE_MAP = {
    "MERATUS LINE, PT": "Meratus Line",
    "SALAM PACIFIC INDONESIA LINES, PT": "Salam Pacific Indonesia Lines",
    "TANTO INTIM LINE, PT": "Tanto Intim Line",
    "INDO CONTAINER LINES, PT": "Indo Container Lines",
    "PELAYARAN NUSANTARA PANURJWAN, PT": "Panurjwan",
    "CARAKA TIRTA PERKASA, PT": "Caraka Tirta Perkasa",
    "TEMAS SHIPPING, PT": "Temas Shipping",
}
CAT_ORDER = ["Sebelum operasi", "Selama operasi", "Sesudah operasi", "Waktu menganggur"]


def r2(x):
    if x is None:
        return None
    return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def num(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", ".").strip())
    except ValueError:
        return None


def s(v):
    return re.sub(r"\s+", " ", str(v)).strip() if v is not None else ""


def fmt_id(x, dec=0):
    t = f"{x:,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return t


def gws_list(folder_id):
    params = {"q": f"'{folder_id}' in parents and trashed=false", "pageSize": 200,
              "fields": "files(id,name,mimeType,modifiedTime,size,md5Checksum),nextPageToken",
              "orderBy": "name"}
    out = subprocess.run([GWS, "drive", "files", "list", "--params", json.dumps(params)],
                         capture_output=True, text=True, timeout=120)
    if out.returncode != 0:
        raise RuntimeError(f"Gagal list Drive {folder_id}: {out.stderr[-500:]}")
    data = json.loads(out.stdout)
    files = data.get("files", [])
    token = data.get("nextPageToken")
    while token:
        params["pageToken"] = token
        out = subprocess.run([GWS, "drive", "files", "list", "--params", json.dumps(params)],
                             capture_output=True, text=True, timeout=120)
        if out.returncode != 0:
            raise RuntimeError(f"Gagal list Drive (page): {out.stderr[-500:]}")
        data = json.loads(out.stdout)
        files += data.get("files", [])
        token = data.get("nextPageToken")
    return files


def gws_download(file_id, dest):
    dest.parent.mkdir(parents=True, exist_ok=True)
    out = subprocess.run([GWS, "drive", "files", "get",
                          "--params", json.dumps({"fileId": file_id, "alt": "media"}),
                          "--output", str(dest)],
                         capture_output=True, text=True, timeout=600)
    if out.returncode != 0 or not dest.exists():
        raise RuntimeError(f"Gagal download {file_id} -> {dest}: {out.stderr[-500:]}")


def inventory():
    des = gws_list(DESEMBER_ID)
    recap = [f for f in des if f["name"].startswith(RECAP_PREFIX) and f["name"].endswith(".xlsx")]
    if not recap:
        raise RuntimeError("File rekap Desember tidak ditemukan di folder desember 2026")
    recap = max(recap, key=lambda f: f["modifiedTime"])
    kapal_folder = [f for f in des if f["name"].lower() == "kapal"
                    and f["mimeType"] == "application/vnd.google-apps.folder"]
    if not kapal_folder:
        raise RuntimeError("Folder kapal tidak ditemukan di desember 2026")
    kapal_files = [f for f in gws_list(kapal_folder[0]["id"])
                   if f["name"].lower().endswith(".xlsm")]
    kapal_files.sort(key=lambda f: f["name"])
    return recap, kapal_files


def state_of(recap, kapal_files):
    files = {}
    for f in [recap] + kapal_files:
        files[f["id"]] = {"name": f["name"], "modifiedTime": f["modifiedTime"],
                          "size": f.get("size"), "md5": f.get("md5Checksum")}
    return files


# ---------- parsing rekap ----------
def parse_recap(path, old_dec_line):
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=False, read_only=True)
    rows, causes = [], {}
    uc_total = 0.0
    for sheet in ("Domestik", "Internasional"):
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        grid = list(ws.iter_rows(min_row=1, max_row=200, max_col=116, values_only=True))
        hdr = grid[7] if len(grid) > 7 else []
        for r in grid[8:]:
            # hanya baris kapal: kolom A nomor urut angka + nama kapal.
            # Baris ringkasan di bawah (TOTAL/AVERAGE dll) dilewati.
            if not r or not s(r[1]) or num(r[0]) is None:
                continue
            def dt(v):
                return v if isinstance(v, datetime) else None
            arr, fl, start, end, last = dt(r[10]), dt(r[11]), dt(r[12]), dt(r[13]), dt(r[14])
            if not (arr and fl and start and end and last):
                raise RuntimeError(f"Baris rekap {s(r[1])} tanggal tidak lengkap")
            bt = (last - fl).total_seconds() / 3600
            bwt = (end - start).total_seconds() / 3600
            et, it, nt = num(r[18]), num(r[19]), num(r[23])
            bg, bgt, ml, mlt = num(r[25]) or 0, num(r[26]) or 0, num(r[27]) or 0, num(r[28]) or 0
            uc_total += (num(r[31]) or 0) + (num(r[32]) or 0)  # AF/AG others (UC terpisah)
            raw_line = s(r[6])
            line = old_dec_line.get(s(r[1]).upper()) or LINE_MAP.get(raw_line.upper()) or \
                re.sub(r",?\s*PT\.?$", "", raw_line, flags=re.I).title()
            rows.append({
                "m": 12, "kapal": s(r[1]).upper(), "line": line,
                "voyage": s(r[4]), "berth": s(r[115]),
                "bt": r2(bt), "bwt": r2(bwt), "et": r2(et), "it": r2(it), "nt": r2(nt),
                "etbt": r2(et / bt * 100) if et is not None and bt else None,
                "bg": int(bg), "ml": int(ml), "box": int(bg + ml), "teus": int(bgt + mlt),
                "bch": r2(num(r[35])), "bsh": r2(num(r[38])), "bshb": r2(num(r[40])),
                "bchw": r2(num(r[36])), "bshw": r2(num(r[39])),
                "fl": fl.strftime("%Y-%m-%d"), "ft": fl.strftime("%Y-%m-%dT%H:%M"),
                "arr": arr.strftime("%Y-%m-%dT%H:%M"),
                "loa": num(r[2]), "wt": r2((fl - arr).total_seconds() / 3600),
                "cat": s(r[114]), "ci": r2(num(r[41])),
                "_grt": num(r[3]), "_bgt": int(bgt), "_mlt": int(mlt),
                "_np": r2((start - fl).total_seconds() / 3600),
                "_nd": r2(num(r[21])), "_npo": r2((last - end).total_seconds() / 3600),
                "_cit": r2(num(r[42])), "_atd": last, "_acm": start, "_acp": end,
            })
            for c in range(43, 112):  # AR..DI penyebab NOT/IDLE
                val = num(r[c]) if c < len(r) else None
                if not val:
                    continue
                name = s(hdr[c]) if c < len(hdr) else ""
                name = re.sub(r"^N\d[A-Z]{3} - ", "", name).strip()
                name = name.replace("Open Hatch (Mcgregor or Hidrolic)", "Open Hatch")
                name = name.replace("Close Hatch (Mcgregor or Hidrolic)", "Close Hatch")
                name = name.replace("Trouble Engine / Bunker / Crew / Agent / Ship Crane Trouble",
                                    "Trouble Engine / Bunker / Crew / Agent")
                cat = ("Sebelum operasi" if c <= 58 else "Selama operasi" if c <= 66
                       else "Sesudah operasi" if c <= 81 else "Waktu menganggur")
                causes[(cat, name)] = causes.get((cat, name), 0.0) + val
    cause_rows = [[12, cat, name, r2(v)] for (cat, name), v in
                  sorted(causes.items(), key=lambda kv: (CAT_ORDER.index(kv[0][0]), kv[0][1]))
                  if r2(v)]
    return rows, cause_rows, uc_total


# ---------- parsing .xlsm per kapal ----------
def cell(grid, row, col):  # 1-indexed
    if 1 <= row <= len(grid):
        r = grid[row - 1]
        if r and 1 <= col <= len(r):
            return r[col - 1]
    return None


def parse_dt(v, grid=None, depth=0):
    if isinstance(v, datetime):
        return v
    if v is None or depth > 4:
        return None
    t = str(v).strip()
    m = re.match(r"^=IF\(ISBLANK\(([A-Z]+)(\d+)\),\"\",([A-Z]+)(\d+)\)$", t)
    if m and grid is not None:
        return parse_dt(cell(grid, int(m.group(4)), col_idx(m.group(3))), grid, depth + 1)
    m = re.match(r"^=(?:'Input Data'!)?\$?([A-Z]+)\$?(\d+)$", t)
    if m and grid is not None:
        return parse_dt(cell(grid, int(m.group(2)), col_idx(m.group(1))), grid, depth + 1)
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%d-%m-%Y %H:%M", "%d/%m/%Y %H:%M"):
        try:
            return datetime.strptime(t, fmt)
        except ValueError:
            pass
    return None


def col_idx(letters):
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n


def eval_arith(v):
    """Nilai angka atau formula aritmetika sederhana '=226*1+53*2'."""
    if isinstance(v, (int, float)):
        return float(v)
    if v is None:
        return None
    t = str(v).strip()
    if t.startswith("="):
        expr = t[1:]
        if re.fullmatch(r"[0-9.+\-*/() ]+", expr):
            try:
                return float(eval(compile(ast.parse(expr, mode="eval"), "<f>", "eval"),
                                  {"__builtins__": {}}, {}))
            except Exception:
                return None
        return None
    return num(t)


def nc(n):
    n = re.sub(r"\s+", "", str(n or "").upper()).replace("QCC", "CC", 1) \
        if str(n or "").upper().startswith("QCC") else re.sub(r"\s+", "", str(n or "").upper())
    m = re.match(r"^CC0?(\d)$", n)
    return f"CC0{m.group(1)}" if m else n


def line_name_kapal(raw):
    t = re.sub(r",?\s*PT\.?$", "", s(raw), flags=re.I).strip()
    if re.search(r"salam pacific", t, re.I):
        return "SPIL"
    return t.title()


def parse_kapal(path, fname, recap_row, warnings_out):
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=False, read_only=True)
    idg = list(wb["Input Data"].iter_rows(min_row=1, max_row=170, max_col=30, values_only=True))
    vig = list(wb["Vessel_Information"].iter_rows(min_row=1, max_row=35, max_col=6, values_only=True))
    pcg = list(wb["Performance_Crane"].iter_rows(min_row=40, max_row=45, max_col=9, values_only=True)) \
        if "Performance_Crane" in wb.sheetnames else []
    g = lambda r, c: cell(idg, r, c)
    kapal = s(g(3, 4)).upper()
    ata, atb, acm, acp, atd = (parse_dt(g(r, 5), idg) for r in (12, 13, 14, 15, 16))
    if not all([kapal, ata, atb, acm, acp, atd]):
        raise RuntimeError(f"{fname}: identitas/tanggal kapal tidak lengkap")
    iso = lambda d: d.strftime("%Y-%m-%dT%H:%M")
    bt = (atd - atb).total_seconds() / 3600
    bwt = (acp - acm).total_seconds() / 3600
    nd = num(cell(pcg, 4, 7)) if pcg else None   # Performance_Crane G43 NOT DURING irisan
    it = num(cell(pcg, 4, 8)) if pcg else None   # H43 IDLE irisan
    if nd is None or it is None:
        warnings_out.append(f"{kapal}: NOT DURING/IDLE irisan Performance_Crane kosong, memakai rekap")
        nd = recap_row["_nd"] if recap_row else 0
        it = recap_row["it"] if recap_row else 0
    np_ = (acm - atb).total_seconds() / 3600
    npo = (atd - acp).total_seconds() / 3600
    et = bwt - nd - it
    db, lb = eval_arith(g(20, 5)) or 0, eval_arith(g(20, 6)) or 0
    dt_, lt = eval_arith(g(21, 5)) or 0, eval_arith(g(21, 6)) or 0
    uc = sum(eval_arith(g(r, 19)) or 0 for r in range(20, 24))
    if uc:
        warnings_out.append(f"{kapal}: UC {uc:g} unit tercatat terpisah, tidak masuk box/TEU")
    # event NOT/IDLE baris 56-155
    ev = []
    for r in range(56, 156):
        reason, alat = s(g(r, 4)), s(g(r, 5))
        s0, e0 = parse_dt(g(r, 7), idg), parse_dt(g(r, 8), idg)
        if not reason or not s0 or not e0:
            continue
        du = (e0 - s0).total_seconds() / 3600
        if du < 0:
            warnings_out.append(f"{kapal}: event {reason} durasi negatif dilewati")
            continue
        ev.append([s(g(r, 3)), reason, nc(alat) if re.match(r"^Q?CC", alat, re.I) else alat.upper(),
                   iso(s0), iso(e0), r2(du), s(g(r, 10))])
    # crane baris 39-42, B/M per crane baris 20-23 kolom L/M
    cr = []
    for i in range(4):
        r = 39 + i
        name = s(g(r, 3))
        s0, e0 = parse_dt(g(r, 5), idg), parse_dt(g(r, 6), idg)
        if not name or name == "-" or not s0 or not e0:
            continue
        cdb = eval_arith(g(20 + i, 12)) or 0
        clb = eval_arith(g(20 + i, 13)) or 0
        cbwt = (e0 - s0).total_seconds() / 3600
        stop = sum(e[5] for e in ev if e[2] == nc(name) and e[0] in ("NOT2", "IDLE"))
        cet = cbwt - stop
        if cet <= 0:
            warnings_out.append(
                f"{kapal}: ET crane {nc(name)} <= 0 (stoppage {stop:.2f} jam >= BWT crane "
                f"{cbwt:.2f} jam, kemungkinan stoppage mulai sebelum sandar) — BCH crane kosong")
        cr.append({"n": nc(name), "q": f"QC0{i+1}", "s": iso(s0), "e": iso(e0),
                   "bwt": r2(cbwt), "et": r2(cet), "db": int(cdb), "lb": int(clb),
                   "bch": r2((cdb + clb) / cet) if cet > 0 else None})
    yd = [[s(g(r, 3)), int(num(g(r, 5)))] for r in range(47, 52)
          if s(g(r, 3)) and num(g(r, 5)) is not None]
    if not yd:
        warnings_out.append(f"{kapal}: alat lapangan kosong di file laporan")
    # produksi per jam: bucket mulai commence, lalu tiap jam bulat
    pairs = [(14, 15), (18, 19), (22, 23), (26, 27)]
    hr_c = [c["n"] for c in cr]
    hr_r = []
    bucket = acm
    row = 33
    while bucket < acp and row <= 200:
        vals = []
        for i in range(len(cr)):
            dc, lc = pairs[i]
            vals.append([int(eval_arith(g(row, dc)) or 0), int(eval_arith(g(row, lc)) or 0)])
        hr_r.append([iso(bucket), vals])
        nxt = bucket.replace(minute=0, second=0) + timedelta(hours=1)
        bucket = nxt if nxt > bucket else bucket + timedelta(hours=1)
        row += 1
    tg_map = {"berthing time": "bt", "berth working time": "bwt", "efektif time": "et",
              "idle time": "it", "not operation time": "nt", "et/bt": "etbt",
              "bch et": "bche", "bch bwt": "bchw", "bch bt": "bchb",
              "bsh et": "bshe", "bsh bwt": "bshw", "bsh bt": "bshb"}
    tg = {}
    for r in range(11, 36):
        label = re.sub(r"\s*\(.*\)", "", s(cell(vig, r, 2)).lower())
        if label in tg_map and num(cell(vig, r, 4)) is not None:
            tg[tg_map[label]] = num(cell(vig, r, 4))
    v = {
        "file": fname, "kapal": kapal,
        "loa": recap_row["loa"] if recap_row else None,
        "grt": recap_row["_grt"] if recap_row else None,
        "vi": s(g(5, 4)), "vo": s(g(6, 4)), "line": line_name_kapal(g(4, 4)),
        "svc": s(g(9, 4)), "pol": s(g(5, 8)), "pod": s(g(4, 8)),
        "ata": iso(ata), "atb": iso(atb), "acm": iso(acm), "acp": iso(acp), "atd": iso(atd),
        "bt": r2(bt), "bwt": r2(bwt), "et": r2(et), "it": r2(it),
        "np": r2(np_), "nd": r2(nd), "npo": r2(npo), "nt": r2(np_ + nd + npo),
        "etbt": r2(et / bt * 100) if bt else None,
        "db": int(db), "dt": int(dt_), "lb": int(lb), "lt": int(lt),
        "box": int(db + lb), "teus": int(dt_ + lt),
        "bche": recap_row["bch"] if recap_row else None,
        "bchw": recap_row["bchw"] if recap_row else None,
        "bchb": r2((db + lb) / bt) if bt else None,
        "bshe": recap_row["bsh"] if recap_row else None,
        "bshw": recap_row["bshw"] if recap_row else None,
        "bshb": recap_row["bshb"] if recap_row else None,
        "cib": recap_row["ci"] if recap_row else None,
        "cit": recap_row["_cit"] if recap_row else None,
        "rmk": recap_row["cat"] if recap_row else "",
        "id": f"{kapal}|{s(g(5, 4))}", "tg": tg, "cr": cr, "yd": yd, "ev": ev,
        "hr": {"c": hr_c, "r": hr_r},
    }
    v["ok"] = bool(v["bt"] and 0 < v["bt"] < 500 and v["box"] > 0)
    return v


# ---------- patch halaman ----------
def patch_index(html, dec, causes, recap_name, now_wita):
    n = len(dec)
    box = sum(r["box"] for r in dec); teus = sum(r["teus"] for r in dec)
    bg = sum(r["bg"] for r in dec); ml = sum(r["ml"] for r in dec)
    bgt = sum(r["_bgt"] for r in dec); mlt = sum(r["_mlt"] for r in dec)
    avg = lambda k: sum(r[k] for r in dec) / n
    last = max(dec, key=lambda r: r["_atd"])
    last_s = (f"{last['kapal']} berangkat {last['_atd'].day} {BLN[last['_atd'].month-1]} "
              f"{last['_atd'].year} pukul {last['_atd']:%H.%M} WITA")
    top = sorted(causes, key=lambda c: -c[3])[:3]
    top_s = ", ".join(f"{c[2]} {fmt_id(c[3], 1)} jam" for c in top)
    truck_pure = sum(c[3] for c in causes if c[2] in ("Waiting Truck", "Waiting Container"))
    truck_all = sum(c[3] for c in causes
                    if c[2].startswith(("Waiting Truck", "Waiting Container")))
    truck_note = (f" Menunggu truk/kontainer semua varian (Heavy Traffic, Yard Clash, "
                  f"Yard Crane not Ready) {fmt_id(truck_all, 1)} jam = "
                  f"{fmt_id(truck_all / n, 1)} jam crane/kapal; nama murni saja "
                  f"{fmt_id(truck_pure, 1)} jam = {fmt_id(truck_pure / n, 1)} jam crane/kapal.")
    total_kapal = 939 + n
    # box Jan-Nov dari data lama tidak diketahui di sini; diisi pemanggil lewat placeholder
    inner = f"""<section class="card" id="desember-sementara">
  <h2>Update Desember 2026 sementara</h2>
  <p class="asof">Data terbaru dari Drive Laporankinerjakapal folder desember 2026, file {recap_name}, disinkronkan otomatis {now_wita.day} {BLN[now_wita.month-1]} {now_wita.year} pukul {now_wita:%H.%M} WITA. Desember masih sementara: {n} kapal, kapal terakhir {last_s}. Grafik, filter bulan, KPI, market share, waiting time, dan penyebab henti di dashboard ini sudah memakai data Desember; teks analisis Januari–November di bawah tetap ditandai sebagai analisis periode itu.</p>
  <p><b>Desember sementara:</b> <b>{n} kapal</b>, <b>{fmt_id(box)} box</b> dan <b>{fmt_id(teus)} TEUs</b> (bongkar {fmt_id(bg)} box / {fmt_id(bgt)} TEUs, muat {fmt_id(ml)} box / {fmt_id(mlt)} TEUs). Rata-rata per kapal: waiting time <b>{fmt_id(avg('wt'),1)} jam</b>, waktu sandar (BT) <b>{fmt_id(avg('bt'),1)} jam</b>, waktu efektif ET/BT <b>{fmt_id(avg('etbt'),1)}%</b>, BCH ET <b>{fmt_id(avg('bch'),1)}</b>, BSH ET <b>{fmt_id(avg('bsh'),1)}</b> dan BSH BT <b>{fmt_id(avg('bshb'),1)}</b>. Penyebab henti terbesar Desember: {top_s}.{truck_note}</p>
  <p><b>Januari–Desember sementara:</b> <b>{fmt_id(total_kapal)} kapal</b>, <b>__BOX_TOTAL__ box</b> dan <b>{fmt_id(TEUS_JAN_NOV_RES + teus, 1)} TEUs</b>, atau <b>{fmt_id((TEUS_JAN_NOV_RES + teus) / RKAP_2026 * 100, 1)}%</b> dari RKAP 2026 sebesar {fmt_id(RKAP_2026)} TEUs. Sisa target <b>{fmt_id(RKAP_2026 - TEUS_JAN_NOV_RES - teus, 1)} TEUs</b>. TEUs Desember sendiri baru {fmt_id(teus / RKAP_DESEMBER * 100, 1)}% dari target RKAP Desember {fmt_id(RKAP_DESEMBER)} TEUs karena bulan belum selesai.</p>
  <p class="cap">Catatan angka: total TEUs Januari–November memakai angka resmi form input (545.992,5 TEUs), sehingga total Januari–Desember {fmt_id(TEUS_JAN_NOV_RES + teus, 1)} TEUs; penjumlahan TEUs per kapal yang dibulatkan menghasilkan __TEUS_PERKAPAL__ TEUs.</p>
</section>"""
    new, cnt = re.subn(r'<section class="card" id="desember-sementara">.*?</section>',
                       lambda m: inner, html, count=1, flags=re.S)
    if cnt != 1:
        raise RuntimeError("Anchor section desember-sementara tidak ditemukan di index.html")
    return new


def patch_kapal_note(html, n):
    note = (f'<section class="card"><h2>Catatan update Desember</h2><p class="cap">'
            f'Dashboard utama dan detail per kapal di halaman ini sudah diperbarui otomatis '
            f'dengan {n} kapal Desember sementara dari Drive Laporankinerjakapal/desember 2026 '
            f'(folder kapal + file rekap Desember), termasuk linimasa crane dan event NOT/IDLE. '
            f'Data receiving/delivery gerbang (gate) masih November 2026 karena file gate '
            f'Desember belum ada di Drive.</p></section>')
    new, cnt = re.subn(r'<section class="card"><h2>Catatan update Desember</h2>.*?</section>',
                       lambda m: note, html, count=1, flags=re.S)
    if cnt != 1:
        raise RuntimeError("Anchor catatan update Desember tidak ditemukan di kapal.html")
    return new


def patch_metodologi(html, dec, causes, jan_nov=None):
    """Perbarui baris Desember tabel metodologi & fallback panel KPI.

    Bagian ini statis (tidak dihitung ulang JS enhancer untuk tabelnya),
    jadi tanpa patch ini angkanya tertinggal di snapshot 18 kapal walau
    ringkasan atas sudah memakai kapal Desember terbaru.
    """
    n = len(dec)
    avg = lambda k: sum(r[k] for r in dec) / n
    f1 = lambda x: fmt_id(x, 1)
    truck_all = sum(c[3] for c in causes
                    if c[2].startswith(("Waiting Truck", "Waiting Container")))
    truck_pure = sum(c[3] for c in causes
                     if c[2] in ("Waiting Truck", "Waiting Container"))
    rest = sum(c[3] for c in causes if c[2] == "Rest")
    row = (f'<tr><td>Des sementara</td><td class="n">{n}</td>'
           f'<td class="n">{f1(avg("etbt"))}%</td>'
           f'<td class="n">{f1(sum(r["et"] for r in dec) / sum(r["bt"] for r in dec) * 100)}%</td>'
           f'<td class="n">{f1(avg("bshb"))}</td>'
           f'<td class="n">{f1(sum(r["box"] for r in dec) / sum(r["bt"] for r in dec))}</td>'
           f'<td class="n">{fmt_id(avg("bsh") / avg("bch"), 2)}</td>'
           f'<td class="n">{f1(truck_all / n)}</td>'
           f'<td class="n">{f1(truck_pure / n)}</td>'
           f'<td class="n">{f1(rest / n)}</td></tr>')
    # BOR efektif Desember: jam sandar (first line s.d. ATD) 1 Desember pukul
    # 00.00 s.d. tanggal keberangkatan kapal terakhir pukul 00.00, dibagi
    # 3 tambatan. Kapal Working sesudah batas itu belum terhitung.
    bor_txt = None
    try:
        akhir = max(r["_atd"] for r in dec).replace(hour=0, minute=0, second=0,
                                                   microsecond=0)
        awal = akhir.replace(day=1)
        if akhir > awal:
            jam = 0.0
            # Kapal bulan sebelumnya yang masih sandar 1 Desember ikut terhitung
            # (jan_nov dari data.json lama, ATD = first line + BT).
            rows_bor = list(dec) + [
                {"ft": r["ft"], "_atd": datetime.fromisoformat(r["ft"])
                 + timedelta(hours=r["bt"])}
                for r in (jan_nov or []) if r.get("ft") and r.get("bt")]
            for r in rows_bor:
                s0 = datetime.fromisoformat(r["ft"])
                e0 = r["_atd"]
                s1, e1 = max(s0, awal), min(e0, akhir)
                if e1 > s1:
                    jam += (e1 - s1).total_seconds() / 3600
            bor = jam / ((akhir - awal).total_seconds() / 3600) / 3 * 100
            bor_txt = (f"Desember sementara {f1(bor)}% "
                       f"(1–{akhir.day} Desember pukul 00.00)")
    except Exception:
        bor_txt = None
    subs = [
        (r'<tr><td>Des sementara</td>.*?</tr>', row, "baris Des metodologi"),
        (r'data-displayed-truck-dec="[\d.]+"',
         f'data-displayed-truck-dec="{truck_all / n:.1f}"',
         "atribut audit truk Desember"),
        (r"inilah definisi angka tampil 1,1 / 2,8 / 4,4 / [\d,]+",
         f"inilah definisi angka tampil 1,1 / 2,8 / 4,4 / {f1(truck_all / n)}",
         "catatan kaki truk metodologi"),
        (r'(<div class="kv" id="kpi-crane-nilai">)[^<]*(</div>)',
         rf'\g<1>{fmt_id(avg("bsh") / avg("bch"), 2)} unit\g<2>',
         "fallback intensitas crane"),
        (r'(<div class="kn" id="kpi-crane-meta">)[^<]*(</div>)',
         rf'\g<1>BSH ET {f1(avg("bsh"))} ÷ BCH ET {f1(avg("bch"))} '
         rf'(rata-rata sederhana per kapal, {n} kapal) · Target ≥1,50\g<2>',
         "fallback meta crane"),
        # Suffix kapal Working (snapshot TOS manual) dipertahankan apa adanya.
        (r'(<div class="kn" id="kpi-antrean-meta">)[^<]*?'
         r'( · Kapal Working[^<]*)?(</div>)',
         rf'\g<1>Pemicu eskalasi ≥4 kapal di labuh · Desember sementara: '
         rf'{sum(1 for r in dec if r["wt"] > 72)} kapal selesai menunggu &gt;72 jam\g<2>\g<3>',
         "fallback meta antrean"),
        (r'(<p class="cap" id="kpi-rekonsiliasi-truk">)[^<]*(</p>)',
         rf'\g<1>Rekonsiliasi Desember: nama murni Waiting Truck '
         rf'{f1(sum(c[3] for c in causes if c[2] == "Waiting Truck"))} jam + '
         rf'Waiting Container '
         rf'{f1(sum(c[3] for c in causes if c[2] == "Waiting Container"))} jam = '
         rf'{f1(truck_pure)} jam ({f1(truck_pure / n)} jam crane/kapal). '
         rf'Angka tampil {f1(truck_all / n)} jam crane/kapal memasukkan semua varian: '
         rf'Waiting Truck* {f1(sum(c[3] for c in causes if c[2].startswith("Waiting Truck")))} jam + '
         rf'Waiting Container* {f1(sum(c[3] for c in causes if c[2].startswith("Waiting Container")))} jam = '
         rf'{f1(truck_all)} jam ÷ {n} kapal.\g<2>',
         "fallback rekonsiliasi truk"),
    ]
    for pat, rep, label in subs:
        html, cnt = re.subn(pat, lambda m, rep=rep: m.expand(rep),
                            html, count=1, flags=re.S)
        if cnt != 1:
            raise RuntimeError(f"Anchor metodologi tidak ditemukan: {label}")
    if bor_txt:
        html, cnt = re.subn(
            r"Desember sementara [\d,]+% \(1–\d+ Desember pukul 00\.00\)",
            lambda m: bor_txt, html, count=1)
        if cnt != 1:
            raise RuntimeError("Anchor BOR Desember tidak ditemukan")
    return html


def patch_readme(text, dec, total_kapal, total_box, total_teus_res, now_wita):
    n = len(dec)
    box = sum(r["box"] for r in dec); teus = sum(r["teus"] for r in dec)
    bg = sum(r["bg"] for r in dec); ml = sum(r["ml"] for r in dec)
    subs = [
        (r"- `data\.json`: .*",
         f"- `data.json`: {fmt_id(total_kapal)} kunjungan (939 Januari–November + {n} Desember sementara) dan penyebab henti"),
        (r"- `kapal\.html` \+ `kapal\.json`: .*",
         f"- `kapal.html` + `kapal.json`: detail kinerja per kapal Januari–Desember sementara ({n} kapal Desember dari folder kapal Drive; gate receiving/delivery masih November)"),
        (r"Data per .*",
         f"Data per {now_wita.day} {BLN[now_wita.month-1]} {now_wita.year}: Desember sementara {n} kapal, "
         f"{fmt_id(box)} box, {fmt_id(teus)} TEUs (bongkar {fmt_id(bg)} box, muat {fmt_id(ml)} box). "
         f"Januari–Desember sementara {fmt_id(total_kapal)} kapal, {fmt_id(total_box)} box, "
         f"{fmt_id(total_teus_res, 1)} TEUs. Sumber Desember: `12-2026 Laporan Kinerja Seluruh Kapal "
         f"(Desember).xlsx` + folder `kapal` di Drive `Laporankinerjakapal/desember 2026`, "
         f"disinkronkan otomatis oleh `sinkron_drive.py`."),
    ]
    for pat, rep in subs:
        text, cnt = re.subn(pat, lambda m, rep=rep: rep, text, count=1)
        if cnt != 1:
            raise RuntimeError(f"Anchor README tidak ditemukan: {pat}")
    return text


def _sub1(html, pat, rep, label, optional=False):
    new, cnt = re.subn(pat, lambda m: rep, html, count=1, flags=re.S)
    if cnt != 1 and not optional:
        raise RuntimeError(f"Anchor analisis tidak ditemukan: {label}")
    return new


def _dec_stats(dec, causes):
    """Angka Desember sementara untuk analisis manajemen & simulasi.

    Tanggal potong = keberangkatan kapal Desember terakhir di rekap.
    Laju Desember = TEUs kapal selesai / tanggal potong (1 s.d. tanggal itu),
    sama seperti hitungan manual 11.680/7 pada 7 Desember.
    """
    n = len(dec)
    avg = lambda k: sum(r[k] for r in dec) / n
    teus = sum(r["teus"] for r in dec)
    cutoff = max(r["_atd"] for r in dec)
    hari = cutoff.day                      # 1..hari Desember sudah berjalan
    sisa_hari = 31 - hari
    total_teus = TEUS_JAN_NOV_RES + teus
    sisa = RKAP_2026 - total_teus
    laju_des = teus / hari
    laju_nov = 51586 / 30
    tunggu_truk = sum(c[3] for c in causes
                      if c[2].startswith(("Waiting Truck", "Waiting Container"))) / n
    tunggu_murni = sum(c[3] for c in causes
                       if c[2] in ("Waiting Truck", "Waiting Container")) / n
    rest = sum(c[3] for c in causes if c[2] == "Rest") / n
    return {
        "n": n, "teus": teus, "box": sum(r["box"] for r in dec),
        "cutoff": cutoff, "hari": hari, "sisa_hari": sisa_hari,
        "total_teus": total_teus, "sisa": sisa,
        "per_hari": sisa / sisa_hari if sisa_hari > 0 else 0,
        "laju_des": laju_des, "laju_nov": laju_nov,
        "wt": avg("wt"), "bt": avg("bt"), "et": avg("et"), "it": avg("it"),
        "nt": avg("nt"), "etbt": avg("etbt"), "bch": avg("bch"), "bsh": avg("bsh"),
        "crane_intensity": avg("bsh") / avg("bch") if avg("bch") else 0,
        "bshw": avg("bshw"), "bshb": avg("bshb"),
        "tunggu_truk": tunggu_truk, "tunggu_murni": tunggu_murni, "rest": rest,
        "wt72": sum(1 for r in dec if r["wt"] > 72),
        "kapasitas": 72 / (avg("bt") + 3),
    }


def patch_analisis(html, dec, causes):
    """Perbarui angka Desember di bagian analisis manajemen.

    Dipakai untuk index.html dan analisis-manajemen.html (bagian yang sama).
    Analisis Januari-November tidak disentuh. Anchor yang hilang = gagal,
    supaya sinkronisasi tidak mempublish angka analisis yang basi diam-diam.
    Baris lampiran audit hanya ada di analisis-manajemen.html (opsional).
    """
    st = _dec_stats(dec, causes)
    n, hari, sisa_hari = st["n"], st["hari"], st["sisa_hari"]
    f1 = lambda x: fmt_id(x, 1)
    per_hari = fmt_id(st["per_hari"])
    if sisa_hari > 0:
        judul = ("Target tahunan masih terjangkau, tetapi tanpa cadangan gangguan."
                 if st["per_hari"] <= max(st["laju_nov"], st["laju_des"])
                 else "Target tahunan berisiko tidak tercapai pada laju sekarang.")
        target_li = (
            f"<li><b>{judul}</b> "
            f"Sisa RKAP {f1(st['sisa'])} TEUs dalam {sisa_hari} hari ({hari + 1}–31 Desember) "
            f"berarti perlu {per_hari} TEUs/hari (laju November "
            f"{fmt_id(st['laju_nov'])} TEUs/hari, laju Desember sementara "
            f"{fmt_id(st['laju_des'])} TEUs/hari). Risiko utamanya bukan laju rata-rata, "
            f"melainkan antrean/crane yang membuat kapal tidak selesai sebelum akhir tahun.</li>")
        proy_des = (st["total_teus"] + st["laju_des"] * sisa_hari) / 1000
        proy_nov = (st["total_teus"] + st["laju_nov"] * sisa_hari) / 1000
        proy_kata = ("Keduanya di atas RKAP"
                     if min(proy_des, proy_nov) * 1000 > RKAP_2026
                     else "Bandingkan keduanya dengan RKAP "
                          f"{fmt_id(RKAP_2026)} TEUs")
        kapal_per_hari = st["per_hari"] / (st["teus"] / n)
        target_p = (
            f"<p><b>Hitungan target Desember.</b> Realisasi s.d. {hari} Desember "
            f"{f1(st['total_teus'])} TEUs; sisa {f1(st['sisa'])} TEUs. Dibagi {sisa_hari} hari "
            f"tersisa ({hari + 1}–31 Desember) = <b>{per_hari} TEUs/hari</b>. Laju November "
            f"51.586/30 = {fmt_id(st['laju_nov'])} TEUs/hari dan laju 1–{hari} Desember "
            f"{fmt_id(st['teus'])}/{hari} = {fmt_id(st['laju_des'])} TEUs/hari. Bila laju "
            f"Desember sementara bertahan, akhir tahun sekitar {f1(proy_des)} ribu TEUs; bila "
            f"laju November bertahan, sekitar {f1(proy_nov)} ribu TEUs. {proy_kata}, "
            f"dengan catatan laju dihitung dari kapal selesai dan mengasumsikan tidak ada "
            f"penutupan/gangguan besar. Kebutuhan setara sekitar {f1(kapal_per_hari)} kapal "
            f"selesai per hari pada ukuran Desember sementara "
            f"({fmt_id(st['teus'] / n)} TEUs/kapal), dibandingkan kapasitas hitungan "
            f"{f1(st['kapasitas'])} kapal/hari pada BT {f1(st['bt'])} jam + jeda 3 jam — "
            f"tetapi antrean yang sudah terbentuk membuat ketepatan selesai lebih menentukan "
            f"daripada rata-rata.</p>")
    else:
        target_li = (
            f"<li><b>Target tahunan:</b> realisasi Januari–Desember {f1(st['total_teus'])} "
            f"TEUs dari RKAP {fmt_id(RKAP_2026)} TEUs "
            f"({f1(st['total_teus'] / RKAP_2026 * 100)}%).</li>")
        target_p = (
            f"<p><b>Hitungan target Desember.</b> Realisasi akhir Desember "
            f"{f1(st['total_teus'])} TEUs dari RKAP {fmt_id(RKAP_2026)} TEUs "
            f"({f1(st['total_teus'] / RKAP_2026 * 100)}%).</p>")

    subs = [
        (r"Desember sementara s\.d\. \d+ Desember 2026",
         f"Desember sementara s.d. {hari} Desember 2026", "subjudul analisis", True),
        (r"ditambah Desember sementara \d+ kapal sampai \d+ Desember 2026",
         f"ditambah Desember sementara {n} kapal sampai {hari} Desember 2026", "asof analisis"),
        (r"\(939 kunjungan Januari–November, \d+ Desember\)",
         f"(939 kunjungan Januari–November, {n} Desember)", "asof kunjungan"),
        (r"November 59,9 jam dan Desember sementara [\d,]+ jam\. BT naik dari 16,7 menjadi "
         r"21,5 jam \(November 23,1; Desember [\d,]+\), sedangkan BSH BT turun dari 30,8 "
         r"menjadi 25,2 \(November 22,5; Desember [\d,]+\)\.",
         f"November 59,9 jam dan Desember sementara {f1(st['wt'])} jam. BT naik dari 16,7 "
         f"menjadi 21,5 jam (November 23,1; Desember {f1(st['bt'])}), sedangkan BSH BT "
         f"turun dari 30,8 menjadi 25,2 (November 22,5; Desember {f1(st['bshb'])}).",
         "ringkasan eksekutif operasi"),
        (r"menunggu truk/kontainer gabungan [\d,]+ jam crane per kapal \(semua varian; "
         r"nama murni saja [\d,]+ jam/kapal\) dan Rest [\d,]+ jam "
         r"per kapal pada \d+ kapal pertama\.",
         f"menunggu truk/kontainer gabungan {f1(st['tunggu_truk'])} jam crane per kapal "
         f"(semua varian; nama murni saja {f1(st['tunggu_murni'])} jam/kapal) dan "
         f"Rest {f1(st['rest'])} jam per kapal pada {n} kapal pertama.",
         "ringkasan eksekutif penyebab"),
        (r"<li><b>Target tahunan.*?</li>", target_li, "ringkasan eksekutif target"),
        (r"101,2% Jan–Nov; [\d,]+% s\.d\. \d+ Des",
         f"101,2% Jan–Nov; {f1(st['total_teus'] / RKAP_2026 * 100)}% s.d. {hari} Des",
         "tabel capaian RKAP"),
        (r"<p><b>Hitungan target Desember\.</b>.*?</p>", target_p, "paragraf target"),
    ]
    for pat, rep, label, *opt in subs:
        html = _sub1(html, pat, rep, label, optional=bool(opt))

    # Kolom "Des sementara" pada tabel operasi: sel ke-4 setelah label baris.
    rows = [
        ("Waiting time (jam)", f1(st["wt"])),
        ("BT / ET / IT / NOT (jam)",
         f"{f1(st['bt'])} / {f1(st['et'])} / {f1(st['it'])} / {f1(st['nt'])}"),
        ("ET/BT (rata-rata sederhana)", f"{f1(st['etbt'])}%"),
        ("BCH ET / BSH BWT / BSH BT",
         f"{f1(st['bch'])} / {f1(st['bshw'])} / {f1(st['bshb'])}"),
        ("Intensitas Crane/Kapal (BSH ET / BCH ET)",
         fmt_id(st["crane_intensity"], 2)),
        ("Menunggu truk/kontainer (jam crane/kapal)", f1(st["tunggu_truk"])),
        ("Rest/ibadah/libur (jam crane/kapal)", f1(st["rest"])),
        ("Kapal menunggu &gt;72 jam", f"{st['wt72']} dari {n}"),
    ]
    for label, val in rows:
        pat = (r"(<td>" + re.escape(label) + r"</td>(?:<td class=\"n\">[^<]*</td>){3}"
               r"<td class=\"n\">)[^<]*(</td>)")
        new, cnt = re.subn(pat, lambda m: m.group(1) + val + m.group(2), html, count=1)
        if cnt != 1:
            raise RuntimeError(f"Anchor tabel operasi tidak ditemukan: {label}")
        html = new

    truck_pure_h = sum(c[3] for c in causes if c[2] == "Waiting Truck")
    cont_pure_h = sum(c[3] for c in causes if c[2] == "Waiting Container")
    truck_all_h = sum(c[3] for c in causes
                      if c[2].startswith(("Waiting Truck", "Waiting Container")))
    html = _sub1(
        html,
        r"Desember: nama murni [\d,]+ \+ [\d,]+ = [\d,]+ jam \([\d,]+/kapal\), "
        r"semua varian [\d,]+ jam \([\d,]+/kapal\)\.",
        f"Desember: nama murni {f1(truck_pure_h)} + {f1(cont_pure_h)} = "
        f"{f1(truck_pure_h + cont_pure_h)} jam ({f1(st['tunggu_murni'])}/kapal), "
        f"semua varian {f1(truck_all_h)} jam ({f1(st['tunggu_truk'])}/kapal).",
        "catatan kaki truk/kontainer Desember")
    html = _sub1(
        html,
        r"pada BT [\d,]+ jam kapasitas hanya [\d,]+ kapal/hari",
        f"pada BT {f1(st['bt'])} jam kapasitas hanya {f1(st['kapasitas'])} kapal/hari",
        "kapasitas dermaga")
    if sisa_hari > 0:
        for pat, rep, label in [
            (r"≥[\d.]+ TEUs/hari; BT mingguan", f"≥{per_hari} TEUs/hari; BT mingguan",
             "target 30 hari"),
            (r"laju TEUs Desember &lt;[\d.]+/hari",
             f"laju TEUs Desember &lt;{per_hari}/hari", "pemicu eskalasi"),
            (r"Des ≥[\d.]+/hari; pantau Full", f"Des ≥{per_hari}/hari; pantau Full",
             "KPI TEUs/hari"),
        ]:
            html = _sub1(html, pat, rep, label)

    # Lampiran audit (hanya analisis-manajemen.html).
    html = _sub1(
        html,
        r"<li>Desember sementara: \d+ kapal, [\d.]+ box, [\d.]+ TEUs, waiting [\d,]+ jam, "
        r"BT [\d,]+ jam, BSH BT [\d,]+\.</li>",
        f"<li>Desember sementara: {n} kapal, {fmt_id(st['box'])} box, "
        f"{fmt_id(st['teus'])} TEUs, waiting {f1(st['wt'])} jam, BT {f1(st['bt'])} jam, "
        f"BSH BT {f1(st['bshb'])}.</li>",
        "lampiran Desember", optional=True)
    html = _sub1(
        html,
        r"→ [\d,]+ \(Des sementara\); rest/ibadah/libur 2,0 → 2,7 → 3,7 → [\d,]+\.",
        f"→ {f1(st['tunggu_truk'])} (Des sementara); rest/ibadah/libur 2,0 → 2,7 → 3,7 → "
        f"{f1(st['rest'])}.",
        "lampiran penyebab", optional=True)
    if sisa_hari > 0:
        html = _sub1(
            html,
            r"sisa setahun setelah \d+ Des [\d.,]+ TEUs = [\d.]+ TEUs/hari selama \d+ hari\.",
            f"sisa setahun setelah {hari} Des {f1(st['sisa'])} TEUs = {per_hari} TEUs/hari "
            f"selama {sisa_hari} hari.",
            "lampiran RKAP", optional=True)
    html = _sub1(
        html,
        r"ditambah BSH BT [\d,]+ agar tidak tertukar",
        f"ditambah BSH BT {f1(st['bshb'])} agar tidak tertukar",
        "lampiran BSH BT Desember", optional=True)
    return html


def patch_direksi(html, dec, causes, total_kapal, total_box):
    """Perbarui angka kapal Desember/RKAP di direksi.html.

    YOR, dwelling, dan nama kapal Working adalah snapshot TOS manual di
    halaman itu; sinkron Drive tidak punya sumbernya, jadi tidak disentuh
    dan tanggal snapshotnya tetap tertulis apa adanya di footer.
    TEU kumulatif memakai basis resmi yang sama dengan index.html
    (Jan-Nov form input 545.992,5 + Desember per kapal).
    """
    st = _dec_stats(dec, causes)
    n, hari, sisa_hari = st["n"], st["hari"], st["sisa_hari"]
    f1 = lambda x: fmt_id(x, 1)
    pct = f1(st["total_teus"] / RKAP_2026 * 100)
    if sisa_hari > 0 and st["sisa"] > 0:
        sisa_note = (f"Perlu ±{fmt_id(st['per_hari'])} TEU/hari selama {sisa_hari} hari "
                     f"({hari + 1}–31 Des). Laju 1–{hari} Des ±{fmt_id(st['laju_des'])} "
                     f"TEU/hari")
        target_sisa = (f"selesaikan sisa {f1(st['sisa'])} TEU "
                       f"(±{fmt_id(st['per_hari'])} TEU/hari, {hari + 1}–31 Desember)")
    else:
        sisa_note = f"Realisasi {pct}% RKAP setahun"
        target_sisa = f"jaga realisasi akhir tahun {f1(st['total_teus'])} TEU"
    subs = [
        (r"data kapal selesai s\.d\. \d+ Desember 2026",
         f"data kapal selesai s.d. {hari} Desember 2026", "subjudul direksi"),
        (r"Total Januari–Desember sudah [\d.,]+ TEU \([\d,]+% RKAP",
         f"Total Januari–Desember sudah {f1(st['total_teus'])} TEU ({pct}% RKAP",
         "verdict direksi"),
        (r'(<div class="label">Januari–November</div><div class="num">)[^<]*(</div>)',
         rf"\g<1>{f1(TEUS_JAN_NOV_RES)} TEU\g<2>", "kartu Jan-Nov direksi"),
        (r'(<div class="label">Desember sementara</div><div class="num">)[^<]*'
         r'(</div><div class="note">)[^<]*(</div>)',
         rf"\g<1>{fmt_id(st['teus'])} TEU\g<2>{n} kapal · {fmt_id(st['box'])} box\g<3>",
         "kartu Desember direksi"),
        (r'(<div class="label">Januari–Desember</div><div class="num">)[^<]*'
         r'(</div><div class="note">)[^<]*(</div>)',
         rf"\g<1>{f1(st['total_teus'])} TEU\g<2>{fmt_id(total_kapal)} call · "
         rf"{fmt_id(total_box)} box · {pct}% RKAP\g<3>",
         "kartu Jan-Des direksi"),
        (r'(<div class="label">Kecepatan bongkar muat Desember</div>'
         r'<div class="num warn">)[^<]*(</div><div class="note">BSH BT )[\d,]+'
         r'( box/jam · ET/BT )[\d,]+(%)',
         rf"\g<1>{f1(st['bshb'])}\g<2>{f1(st['bshb'])}\g<3>{f1(st['etbt'])}\g<4>",
         "kartu BSH direksi"),
        (r'(<div class="label">Sisa target RKAP</div><div class="num">)[^<]*'
         r'(</div><div class="note">)[^<]*(<span class="ok">|<\/div>)',
         rf"\g<1>{f1(max(st['sisa'], 0))} TEU\g<2>{sisa_note} \g<3>",
         "kartu sisa RKAP direksi"),
        (r'(<div class="label">Kapal menunggu lama</div><div class="num bad">)[^<]*'
         r'(</div><div class="note">Menunggu sandar lebih dari 72 jam\. '
         r'Rata-rata menunggu )[\d,]+( jam\.</div>)',
         rf"\g<1>{st['wt72']} kapal\g<2>{f1(st['wt'])}\g<3>",
         "kartu waiting direksi"),
        (r"Desember sementara [\d,]+ box/jam dengan ET/BT [\d,]+%",
         f"Desember sementara {f1(st['bshb'])} box/jam dengan ET/BT {f1(st['etbt'])}%",
         "masalah BSH direksi"),
        (r"selesaikan sisa [\d.,]+ TEU \(±[\d.]+ TEU/hari, \d+–31 Desember\)|"
         r"jaga realisasi akhir tahun [\d.,]+ TEU",
         target_sisa, "target sisa direksi"),
        (r"kapal selesai s\.d\. \d+ Desember 2026; YOR snapshot",
         f"kapal selesai s.d. {hari} Desember 2026; YOR snapshot",
         "footer direksi"),
    ]
    for pat, rep_, label in subs:
        html, cnt = re.subn(pat, lambda m, rep_=rep_: m.expand(rep_),
                            html, count=1, flags=re.S)
        if cnt != 1:
            raise RuntimeError(f"Anchor direksi tidak ditemukan: {label}")
    return html


def patch_simulasi(html, dec, causes):
    """Skenario Desember di simulasi.html mengikuti rata-rata Desember terbaru.

    Putaran = (131 jam berlayar+Surabaya + waiting + BT) / 24; kapal yang
    dibutuhkan untuk 2 layanan/minggu = ceil(putaran hari / 3,5).
    """
    import math
    st = _dec_stats(dec, causes)
    n, hari = st["n"], st["hari"]
    wt, bt = st["wt"], st["bt"]
    rot = (131 + wt + bt) / 24
    ships = math.ceil(rot / 3.5)
    fleet = round(n / hari * (wt + bt) / 24)
    f1 = lambda x: fmt_id(x, 1)
    note = ("Kapal ketiga ditambah agar tetap 2 kali seminggu" if ships == 3
            else f"{ships} kapal agar tetap 2 kali seminggu")
    subs = [
        (r'<p class="asof" data-asof="[^"]*">Angka simulasi memakai data kapal sampai '
         r'[^<]*</p>',
         f'<p class="asof" data-asof="2026-12-{hari:02d}">Angka simulasi memakai data kapal '
         f'sampai {hari} Desember 2026. Desember masih sementara: {n} kapal.</p>',
         "asof simulasi"),
        (r"rata-rata \d+ kapal menunggu atau sandar di Banjarmasin setiap saat pada "
         r"Desember sementara",
         f"rata-rata {fleet} kapal menunggu atau sandar di Banjarmasin setiap saat pada "
         f"Desember sementara", "armada Desember"),
        (r"Waktu di Banjarmasin per kunjungan \d+ jam pada Desember sementara",
         f"Waktu di Banjarmasin per kunjungan {round(wt + bt)} jam pada Desember sementara",
         "keandalan Desember"),
        (r"<div class=\"big\">\d+ kapal</div><dl><div><dt>Tunggu sandar</dt><dd>\d+ jam</dd>"
         r"</div><div><dt>Sandar</dt><dd>\d+ jam</dd></div><div><dt>Satu putaran</dt>"
         r"<dd>[\d,]+ hari</dd></div></dl>",
         f"<div class=\"big\">{ships} kapal</div><dl><div><dt>Tunggu sandar</dt>"
         f"<dd>{round(wt)} jam</dd></div><div><dt>Sandar</dt><dd>{round(bt)} jam</dd></div>"
         f"<div><dt>Satu putaran</dt><dd>{f1(rot)} hari</dd></div></dl>",
         "kartu skenario Desember"),
        (r"Desember sementara memakai \d+ kapal pertama; angka berubah mengikuti kapal "
         r"berikutnya\.",
         f"Desember sementara memakai {n} kapal pertama; angka berubah mengikuti kapal "
         f"berikutnya.", "asumsi tunggu sandar"),
        (r"Desember sementara \d+ kapal dalam \d+ hari \(sekitar \d+ kapal\)\.",
         f"Desember sementara {n} kapal dalam {hari} hari (sekitar {fleet} kapal).",
         "asumsi rata-rata kapal"),
        (r"\{ badge: 'SEKARANG', title: 'Desember 2026 sementara', c: 'var\(--now\)', "
         r"wt: [\d.]+, bt: [\d.]+, n: \d+,\s+wtS: '[^']*', wtD: '[^']*', btS: '[^']*', "
         r"btD: '[^']*', rot: '[^']*', rotX: '',\s+note: '[^']*', reveal: 15 \}",
         f"{{ badge: 'SEKARANG', title: 'Desember 2026 sementara', c: 'var(--now)', "
         f"wt: {wt:.2f}, bt: {bt:.2f}, n: {ships},\n"
         f"      wtS: '{round(wt)} jam', wtD: '({f1(wt / 24)} hari)', "
         f"btS: '{round(bt)} jam', btD: '({f1(bt / 24)} hari)', rot: '{f1(rot)} hari', "
         f"rotX: '',\n      note: '{note}', reveal: 15 }}",
         "skenario JS Desember"),
        (r"Pada Desember sementara, kapal menunggu rata-rata \d+ jam sebelum sandar, lalu "
         r"sandar \d+ jam\.",
         f"Pada Desember sementara, kapal menunggu rata-rata {round(wt)} jam sebelum "
         f"sandar, lalu sandar {round(bt)} jam.", "subtitle tunggu"),
        (r"Satu putaran Surabaya – Banjarmasin – Surabaya menjadi [\d,]+ hari\.",
         f"Satu putaran Surabaya – Banjarmasin – Surabaya menjadi {f1(rot)} hari.",
         "subtitle putaran"),
        # _sub1 memakai rep literal (tanpa expand), jadi tulis tag utuhnya.
        (r'<input id="in-wait" type="range" min="0" max="96" step="1" value="[\d.]+">',
         f'<input id="in-wait" type="range" min="0" max="96" step="1" '
         f'value="{round(wt)}">', "slider waiting simulasi"),
        (r'<input id="in-berth" type="range" min="8" max="40" step="0\.5" value="[\d.]+">',
         f'<input id="in-berth" type="range" min="8" max="40" step="0.5" '
         f'value="{round(bt * 2) / 2:g}">', "slider BT simulasi"),
        (r"Di seluruh TPK, pada Desember sementara rata-rata \d+ kapal menunggu atau "
         r"sandar di Banjarmasin setiap saat\.",
         f"Di seluruh TPK, pada Desember sementara rata-rata {fleet} kapal menunggu atau "
         f"sandar di Banjarmasin setiap saat.", "subtitle armada"),
    ]
    for pat, rep, label in subs:
        html = _sub1(html, pat, rep, label)
    return html


def bump_sw(text):
    m = re.search(r"kinerja-tpk-v(\d+)-[a-z0-9-]+", text)
    if not m:
        raise RuntimeError("Versi cache sw.js tidak ditemukan")
    stamp = datetime.now(WITA).strftime("%Y%m%d%H%M")
    return text[:m.start()] + f"kinerja-tpk-v{int(m.group(1))+1}-sinkron{stamp}" + text[m.end():]


def js_syntax_ok(html, name):
    scripts = re.findall(r"<script(?![^>]*\bsrc=)[^>]*>(.*?)</script>", html, re.S)
    for i, code in enumerate(scripts):
        tmp = CACHE / f"cek-{name}-{i}.js"
        tmp.write_text(code)
        out = subprocess.run(["node", "--check", str(tmp)], capture_output=True, text=True)
        if out.returncode != 0:
            raise RuntimeError(f"JS {name} script {i} error: {out.stderr[-400:]}")


def sha(obj):
    return hashlib.sha256(json.dumps(obj, sort_keys=True, ensure_ascii=False).encode()).hexdigest()


def main():
    force = "--force" in sys.argv
    recap, kapal_files = inventory()
    cur_state = state_of(recap, kapal_files)
    old_state = json.loads(STATE.read_text()) if STATE.exists() else {}
    if not force and old_state.get("files") == cur_state:
        print("TIDAK ADA PERUBAHAN: rekap Desember dan "
              f"{len(kapal_files)} file kapal di Drive sama dengan sinkronisasi terakhir "
              f"({old_state.get('last_sync', '-')}). Website tidak diubah.")
        return 0

    changed = [f["name"] for f in [recap] + kapal_files
               if old_state.get("files", {}).get(f["id"]) != cur_state[f["id"]]]
    CACHE.mkdir(exist_ok=True)
    (CACHE / "kapal").mkdir(exist_ok=True)
    def cache_ok(dest, meta):
        if not dest.exists() or dest.stat().st_size != int(meta.get("size") or -1):
            return False
        if meta.get("md5Checksum"):
            h = hashlib.md5()
            with open(dest, "rb") as fh:
                for chunk in iter(lambda: fh.read(1 << 20), b""):
                    h.update(chunk)
            return h.hexdigest() == meta["md5Checksum"]
        return True

    recap_path = CACHE / "rekap.xlsx"
    if not cache_ok(recap_path, recap):
        gws_download(recap["id"], recap_path)
    local_kapal = {}
    for f in kapal_files:
        dest = CACHE / "kapal" / f["name"]
        if not cache_ok(dest, f):
            gws_download(f["id"], dest)
        local_kapal[f["name"]] = dest

    warnings_out = []
    data = json.loads((BASE / "data.json").read_text())
    jan_nov = [r for r in data["r"] if r["m"] != 12]
    jan_nov_causes = [c for c in data["c"] if c[0] != 12]
    old_dec_line = {r["kapal"].upper(): r["line"] for r in data["r"] if r["m"] == 12}
    hash_before = sha(jan_nov) + sha(jan_nov_causes)

    dec, dec_causes, uc_recap = parse_recap(recap_path, old_dec_line)
    if uc_recap:
        warnings_out.append(f"Rekap kolom others/UC total {uc_recap:g} — tidak masuk box/TEU")
    recap_by_name = {r["kapal"]: r for r in dec}

    kapal_entries, seen = [], set()
    for f in kapal_files:
        # cocokkan file ke baris rekap lewat nama kapal di nama file
        match = None
        for name, row in recap_by_name.items():
            if name.replace(" ", "_") in f["name"].upper():
                match = row
                break
        entry = parse_kapal(local_kapal[f["name"]], f["name"], match, warnings_out)
        if match is None:
            match = recap_by_name.get(entry["kapal"])
            if match:
                entry = parse_kapal(local_kapal[f["name"]], f["name"], match, warnings_out)
        if entry["kapal"] not in recap_by_name:
            warnings_out.append(f"File kapal {f['name']} ({entry['kapal']}) tidak ada di rekap")
        elif entry["box"] != recap_by_name[entry["kapal"]]["box"] or \
                entry["teus"] != recap_by_name[entry["kapal"]]["teus"]:
            warnings_out.append(
                f"{entry['kapal']}: box/TEU file kapal {entry['box']}/{entry['teus']} "
                f"!= rekap {recap_by_name[entry['kapal']]['box']}/"
                f"{recap_by_name[entry['kapal']]['teus']}")
        seen.add(entry["kapal"])
        kapal_entries.append(entry)
    for name in recap_by_name:
        if name not in seen:
            warnings_out.append(f"Kapal di rekap tanpa file .xlsm: {name}")

    now_utc = datetime.now(timezone.utc)
    now_wita = now_utc.astimezone(WITA)
    u = now_utc.strftime("%Y-%m-%dT%H:%M:%S.000Z")

    dec_public = [{k: v for k, v in r.items() if not k.startswith("_")} for r in dec]
    new_data = {"u": u, "r": jan_nov + dec_public, "c": jan_nov_causes + dec_causes,
                "fix": data.get("fix", []),
                "f": f"{recap['name']} dari Drive Laporankinerjakapal/desember 2026"}

    kapal = json.loads((BASE / "kapal.json").read_text())
    new_ids = {e["id"] for e in kapal_entries}
    kept = [v for v in kapal["v"] if v.get("id") not in new_ids
            and not (v.get("atb") or "").startswith("2026-12")]
    kapal_hash_before = sha(kept)
    kapal_entries.sort(key=lambda e: e["atb"])
    new_kapal = dict(kapal)
    new_kapal["u"] = u
    new_kapal["v"] = kept + kapal_entries

    total_kapal = len(jan_nov) + len(dec)
    total_box = sum(r["box"] for r in jan_nov) + sum(r["box"] for r in dec)
    total_teus_res = TEUS_JAN_NOV_RES + sum(r["teus"] for r in dec)
    teus_perkapal = sum(r["teus"] for r in jan_nov) + sum(r["teus"] for r in dec)

    index_html = patch_index((BASE / "index.html").read_text(), dec, dec_causes,
                             recap["name"], now_wita)
    index_html = index_html.replace("__BOX_TOTAL__", fmt_id(total_box)) \
                           .replace("__TEUS_PERKAPAL__", fmt_id(teus_perkapal))
    index_html = patch_metodologi(index_html, dec, dec_causes, jan_nov)
    index_html = patch_analisis(index_html, dec, dec_causes)
    analisis_html = patch_analisis((BASE / "analisis-manajemen.html").read_text(),
                                   dec, dec_causes)
    simulasi_html = patch_simulasi((BASE / "simulasi.html").read_text(), dec, dec_causes)
    kapal_html = patch_kapal_note((BASE / "kapal.html").read_text(), len(dec))
    direksi_html = patch_direksi((BASE / "direksi.html").read_text(), dec,
                                 dec_causes, total_kapal, total_box)
    readme = patch_readme((BASE / "README.md").read_text(), dec, total_kapal,
                          total_box, total_teus_res, now_wita)

    # validasi
    assert sha([r for r in new_data["r"] if r["m"] != 12]) + \
        sha([c for c in new_data["c"] if c[0] != 12]) == hash_before, "Jan-Nov berubah!"
    assert sha(kept) == kapal_hash_before
    assert sum(r["box"] for r in dec) == sum(r["bg"] + r["ml"] for r in dec)
    js_syntax_ok(index_html, "index")
    js_syntax_ok(kapal_html, "kapal")
    js_syntax_ok(simulasi_html, "simulasi")
    js_syntax_ok(direksi_html, "direksi")

    # data/kpi-tambahan.json: sinkron terakhir + nilai Desember yang dapat
    # dihitung dari data mentah; field null lain tidak diisi perkiraan.
    kpi_path = BASE / "data" / "kpi-tambahan.json"
    kpi = json.loads(kpi_path.read_text()) if kpi_path.exists() else {}
    kpi["lastSyncIso"] = u
    kpi["timezone"] = "Asia/Makassar"
    live = kpi.setdefault("liveBerthStatus", {})
    # liveYor/liveDwelling/vesselsWorking adalah snapshot TOS manual:
    # sinkron Drive tidak menimpanya dan tidak menggeser tanggal snapshotnya.
    live.pop("asOfIso", None)
    live["vesselsWaitingOver72h"] = sum(1 for r in dec if r["wt"] > 72)
    live["vesselsWaitingOver72hNote"] = (
        f"Kapal Desember sementara ({len(dec)} kapal selesai) dengan waiting "
        f"time >72 jam, dihitung dari data.json.")
    turn = kpi.setdefault("turnaroundBreakdownHours", {})
    turn["period"] = f"Desember 2026 (sementara, {len(dec)} kapal)"
    turn["waitingTimeBerth"] = round(sum(r["wt"] for r in dec) / len(dec), 1)
    turn["waitingTimeBerthNote"] = (
        f"Rata-rata waiting time per kapal Desember sementara dari data.json "
        f"({fmt_id(turn['waitingTimeBerth'], 1)} jam, {len(dec)} kapal).")
    notb = turn.setdefault("notBreakdown", {})
    notb["hatchCoverAndLashing"] = round(sum(
        c[3] for c in dec_causes
        if c[2] in ("Open Hatch", "Close Hatch",
                    "Lashing / Unlashing (Internal)",
                    "Lashing / Unlashing (Eksternal)")), 2)
    notb["weatherRain"] = round(sum(
        c[3] for c in dec_causes if c[2] == "Bad Weather"), 2)
    _cause = lambda name: sum(c[3] for c in dec_causes if c[2] == name)
    notb["hatchCoverAndLashingNote"] = (
        f"Jam crane total Desember: Open Hatch {fmt_id(_cause('Open Hatch'), 2)} + "
        f"Close Hatch {fmt_id(_cause('Close Hatch'), 2)} + Lashing/Unlashing "
        f"Internal {fmt_id(_cause('Lashing / Unlashing (Internal)'), 2)} "
        f"dari data.json c[].")
    notb["weatherRainNote"] = (
        f"Jam crane total Desember: Bad Weather "
        f"{fmt_id(notb['weatherRain'], 2)} dari data.json c[].")

    outputs = {
        "data/kpi-tambahan.json": json.dumps(kpi, ensure_ascii=False, indent=1, sort_keys=True),
        "data.json": json.dumps(new_data, ensure_ascii=False, separators=(",", ":")),
        "kapal.json": json.dumps(new_kapal, ensure_ascii=False, separators=(",", ":")),
        "index.html": index_html,
        "analisis-manajemen.html": analisis_html,
        "simulasi.html": simulasi_html,
        "kapal.html": kapal_html,
        "direksi.html": direksi_html,
        "README.md": readme,
    }
    publish = []
    for name, content in outputs.items():
        p = BASE / name
        if not p.exists() or p.read_text() != content:
            p.write_text(content)
            publish.append(name)
    if publish:
        sw = bump_sw((BASE / "sw.js").read_text())
        (BASE / "sw.js").write_text(sw)
        publish.append("sw.js")

    STATE.write_text(json.dumps(
        {"files": cur_state, "last_sync": now_wita.strftime("%Y-%m-%d %H:%M WITA"),
         "desember": {"kapal": len(dec), "box": sum(r["box"] for r in dec),
                      "teus": sum(r["teus"] for r in dec)}},
        ensure_ascii=False, indent=1))

    print("SINKRONISASI SELESAI")
    print(f"File Drive berubah/baru: {len(changed)}"
          + (": " + ", ".join(changed[:10]) + (" …" if len(changed) > 10 else "") if changed else " (force)"))
    print(f"Desember sementara: {len(dec)} kapal, {fmt_id(sum(r['box'] for r in dec))} box, "
          f"{fmt_id(sum(r['teus'] for r in dec))} TEUs "
          f"(bongkar {fmt_id(sum(r['bg'] for r in dec))}/{fmt_id(sum(r['_bgt'] for r in dec))}, "
          f"muat {fmt_id(sum(r['ml'] for r in dec))}/{fmt_id(sum(r['_mlt'] for r in dec))})")
    print(f"Detail kapal Desember di kapal.json: {len(kapal_entries)} entri "
          f"(total detail {len(new_kapal['v'])} kunjungan)")
    print(f"Januari–Desember sementara: {fmt_id(total_kapal)} kapal, {fmt_id(total_box)} box, "
          f"{fmt_id(total_teus_res, 1)} TEUs resmi")
    print("Publish list: " + (", ".join(publish) if publish else "(tidak ada file berubah)"))
    for name in publish:
        print(f"  - {name} ({(BASE / name).stat().st_size} B)")
    if warnings_out:
        print("Peringatan:")
        for w in warnings_out:
            print(f"  ! {w}")
    else:
        print("Peringatan: tidak ada. Rekap cocok dengan semua file kapal.")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception as e:
        print(f"GAGAL SINKRONISASI: {e}", file=sys.stderr)
        sys.exit(1)
