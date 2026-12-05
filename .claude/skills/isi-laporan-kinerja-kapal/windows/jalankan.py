"""Pengantar untuk isi_laporan.bat (Windows).

Mengambil semua file di folder "masukan", menjalankan isi_laporan.py, menyimpan hasil
ke folder "hasil", lalu menulis ringkasan yang mudah dibaca.
"""

import json
import os
import subprocess
import sys
import tempfile

PROGRAM = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.dirname(PROGRAM)
MASUKAN = os.path.join(BASE, "masukan")
HASIL = os.path.join(BASE, "hasil")


def garis():
    print("-" * 70)


def main():
    os.makedirs(MASUKAN, exist_ok=True)
    os.makedirs(HASIL, exist_ok=True)
    files = [os.path.join(MASUKAN, f) for f in sorted(os.listdir(MASUKAN))
             if not f.startswith("~$") and f.lower().endswith((".xlsm", ".xlsx", ".pdf"))]
    templates = [f for f in files if f.lower().endswith(".xlsm")]
    sumber = [f for f in files if f not in templates]

    garis()
    print("ISI LAPORAN KINERJA KAPAL")
    garis()
    if not templates:
        print("Template .xlsm tidak ada di folder 'masukan'.")
        print("Taruh template kosong dd-mm-yy_Laporan_Kinerja_Kapal_....xlsm di sana.")
        return 1
    if len(templates) > 1:
        print("Ada lebih dari satu file .xlsm di folder 'masukan':")
        for t in templates:
            print("  -", os.path.basename(t))
        print("Sisakan hanya template kosong.")
        return 1
    if not sumber:
        print("Belum ada file sumber (export TOS / PDF) di folder 'masukan'.")
        return 1
    print("Template :", os.path.basename(templates[0]))
    for s in sumber:
        print("Sumber   :", os.path.basename(s))
    garis()
    print("Memproses, tunggu sebentar...")

    tmp = os.path.join(tempfile.gettempdir(), "ringkasan_laporan_kapal.json")
    cmd = [sys.executable, os.path.join(PROGRAM, "isi_laporan.py"),
           "--template", templates[0], "--sumber", *sumber,
           "--out", HASIL, "--json-ringkasan", tmp]
    cfg = os.path.join(PROGRAM, "config.json")
    if os.path.exists(cfg):
        cmd += ["--config", cfg]
    env = dict(os.environ, PYTHONIOENCODING="utf-8")
    r = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", env=env)
    if r.returncode != 0:
        garis()
        print("GAGAL:")
        print((r.stderr or r.stdout).strip()[-2000:])
        return 1

    with open(tmp, encoding="utf-8") as f:
        d = json.load(f)
    pc = d.get("performance_crane", {})
    lines = [
        "Kapal        : %s" % d.get("kapal"),
        "Voyage       : %s" % d.get("voyage"),
        "Shipping line: %s" % d.get("shipping_line"),
        "POL / POD    : %s / %s" % (d.get("pol"), d.get("pod")),
        "ATA          : %s" % d.get("ATA"),
        "ATB          : %s" % d.get("ATB"),
        "Commence     : %s" % d.get("Commence"),
        "Complete     : %s" % d.get("Complete"),
        "ATD          : %s" % d.get("ATD"),
        "Bongkar/Muat : %s / %s box" % (d.get("bongkar_box"), d.get("muat_box")),
        "Crane        : " + "; ".join("%s %s s/d %s (B %s / M %s)" % (
            c["nama"], c["mulai"], c["selesai"], c["bongkar"], c["muat"]) for c in d.get("crane", [])),
        "Baris NOT/IDLE: %s" % d.get("jumlah_baris_not_idle"),
        "Performance_Crane: %s" % ("terisi (NOT irisan %s jam, IDLE irisan %s jam)" % (
            pc.get("NOT_irisan_jam"), pc.get("IDLE_irisan_jam")) if pc.get("dijalankan")
            else "TIDAK terisi, lihat peringatan"),
        "",
        "Alat lapangan (dari %s):" % ((d.get("sumber_tambahan") or {}).get("alat_lapangan_dari")
                                     or "config / tidak ada Manning"),
    ]
    lines += ["  - %s %s: %s" % (a["jenis"], a["jumlah"], a["keterangan"]) for a in d.get("alat_lapangan", [])] \
        or ["  (tidak ada)"]
    lines += ["", "Analisis (Vessel_Information DK8):", "  " + (d.get("analisis_DK8") or "-"), ""]
    if d.get("peringatan"):
        lines.append("PERINGATAN (perlu dicek):")
        lines += ["  %d. %s" % (i + 1, w) for i, w in enumerate(d["peringatan"])]
    else:
        lines.append("Tidak ada peringatan.")

    out = d["output"]
    ringkasan = os.path.splitext(out)[0] + "_ringkasan.txt"
    with open(ringkasan, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")

    garis()
    print("\n".join(lines))
    garis()
    print("SELESAI. File hasil:")
    print("  ", out)
    print("Ringkasan disimpan di:")
    print("  ", ringkasan)
    if hasattr(os, "startfile"):
        os.startfile(HASIL)
    return 0


if __name__ == "__main__":
    sys.exit(main())
