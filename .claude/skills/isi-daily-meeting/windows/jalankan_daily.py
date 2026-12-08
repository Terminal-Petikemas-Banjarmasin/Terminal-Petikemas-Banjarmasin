"""Pengantar untuk daily_meeting.bat (Windows).

Mengambil format DAILY MEETING (.xlsx) dan file sumber di folder "masukan_daily",
menanyakan jam rapat, lalu menyimpan notulen terisi ke folder "hasil".
"""

import datetime as dt
import json
import os
import subprocess
import sys
import tempfile
import warnings

PROGRAM = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.dirname(PROGRAM)
MASUKAN = os.path.join(BASE, "masukan_daily")
HASIL = os.path.join(BASE, "hasil")
sys.path.insert(0, PROGRAM)
warnings.filterwarnings("ignore")


def garis():
    print("-" * 70)


def is_format(path):
    """Format daily meeting: .xlsx yang sel B2 sheet pertamanya 'DAILY MEETING'."""
    try:
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True)
        ws = wb.worksheets[0]
        ok = any(str(c.value or "").strip().upper() == "DAILY MEETING"
                 for row in ws.iter_rows(min_row=1, max_row=4, max_col=4) for c in row)
        wb.close()
        return ok
    except Exception:  # noqa: BLE001
        return False


def tanya_waktu(cfg):
    jam = cfg.get("jam_rapat", "10:00")
    bawaan = dt.datetime.combine(dt.date.today(), dt.datetime.strptime(jam, "%H:%M").time())
    while True:
        s = input("Tanggal & jam rapat [Enter = %s] (format dd-mm-yyyy hh:mm): "
                  % bawaan.strftime("%d-%m-%Y %H:%M")).strip()
        if not s:
            return bawaan
        for f in ("%d-%m-%Y %H:%M", "%d-%m-%Y %H.%M", "%d/%m/%Y %H:%M", "%Y-%m-%d %H:%M"):
            try:
                return dt.datetime.strptime(s, f)
            except ValueError:
                pass
        print("Format tidak dikenali, contoh: 08-12-2026 10:00")


def main():
    os.makedirs(MASUKAN, exist_ok=True)
    os.makedirs(HASIL, exist_ok=True)
    files = []
    for root, _, names in os.walk(MASUKAN):
        files += [os.path.join(root, n) for n in sorted(names)
                  if not n.startswith("~$") and n.lower().endswith((".xlsx", ".xlsm", ".pdf"))]
    formats = [f for f in files if f.lower().endswith(".xlsx") and is_format(f)]
    sumber = [f for f in files if f not in formats]

    garis()
    print("ISI DAILY MEETING")
    garis()
    if len(formats) != 1:
        print("Folder 'masukan_daily' harus berisi tepat satu format DAILY MEETING (.xlsx); ditemukan %d."
              % len(formats))
        for f in formats:
            print("  -", os.path.basename(f))
        return 1
    cfg_path = os.path.join(PROGRAM, "config_daily.json")
    cfg = {}
    if os.path.exists(cfg_path):
        with open(cfg_path, encoding="utf-8") as f:
            cfg = json.load(f)
    print("Format :", os.path.basename(formats[0]))
    print("Sumber : %d file" % len(sumber))
    waktu = tanya_waktu(cfg)
    garis()
    print("Memproses, tunggu sebentar...")

    fd, js = tempfile.mkstemp(suffix=".json")
    os.close(fd)
    cmd = [sys.executable, os.path.join(PROGRAM, "isi_daily_meeting.py"), "--template", formats[0],
           "--sumber", *sumber, "--waktu", waktu.strftime("%Y-%m-%d %H:%M"),
           "--out", HASIL + os.sep, "--json-ringkasan", js]
    if cfg:
        cmd += ["--config", cfg_path]
    r = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8",
                       env=dict(os.environ, PYTHONIOENCODING="utf-8"))
    if r.returncode != 0:
        garis()
        print("GAGAL:")
        print((r.stderr or r.stdout).strip()[-2000:])
        return 1
    with open(js, encoding="utf-8") as f:
        d = json.load(f)
    os.remove(js)

    lines = ["Rapat        : %s (sheet %s)" % (d["waktu_rapat"], d["sheet"]),
             "Manning      : %s" % (d.get("manning_dipakai") or "-")]
    for b, kap in sorted(d.get("berth", {}).items(), key=lambda x: int(x[0])):
        lines.append("BERTH %-7s: %s" % (b, " / ".join(kap) or "-"))
    lines.append("Dokumen dicentang: " + ", ".join(k for k, v in d.get("dokumen", {}).items() if v))
    lines.append("")
    for k, v in d["teks"].items():
        lines.append("%s: %s" % (k, v or "(kosong)"))
    lines.append("")
    if d.get("peringatan"):
        lines.append("PERINGATAN (perlu dicek):")
        lines += ["  %d. %s" % (i + 1, w) for i, w in enumerate(d["peringatan"])]
    ring = os.path.splitext(d["output"])[0] + "_ringkasan.txt"
    with open(ring, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")
    garis()
    print("\n".join(lines))
    garis()
    print("SELESAI. File hasil:")
    print("  ", d["output"])
    if hasattr(os, "startfile"):
        os.startfile(HASIL)
    return 0


if __name__ == "__main__":
    sys.exit(main())
