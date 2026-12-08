"""Pengantar untuk isi_laporan.bat (Windows).

Mengambil semua file di folder "masukan" (boleh banyak kapal sekaligus, boleh dalam
subfolder), mengisi satu laporan per kapal ke folder "hasil", lalu menulis ringkasan
yang mudah dibaca untuk tiap kapal.
"""

import os
import sys

PROGRAM = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.dirname(PROGRAM)
MASUKAN = os.path.join(BASE, "masukan")
HASIL = os.path.join(BASE, "hasil")
sys.path.insert(0, PROGRAM)

import proses_banyak  # noqa: E402


def garis():
    print("-" * 70)


def teks_ringkasan(d):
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
    return lines


def main():
    os.makedirs(MASUKAN, exist_ok=True)
    os.makedirs(HASIL, exist_ok=True)
    files = proses_banyak.kumpulkan_file([MASUKAN])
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
            print("  -", os.path.relpath(t, MASUKAN))
        print("Sisakan hanya template kosong.")
        return 1
    if not sumber:
        print("Belum ada file sumber (export TOS / PDF) di folder 'masukan'.")
        return 1
    print("Template :", os.path.basename(templates[0]))
    print("Sumber   : %d file" % len(sumber))
    garis()

    cfg = os.path.join(PROGRAM, "config.json")
    hasil = proses_banyak.proses(templates[0], sumber, HASIL,
                                 cfg if os.path.exists(cfg) else None, log=print)

    for h in hasil:
        garis()
        if h["status"] != "OK":
            print("GAGAL %s:" % h["kode"])
            print(h["pesan"])
            continue
        d = h["ringkasan"]
        lines = teks_ringkasan(d)
        ringkasan = os.path.splitext(h["output"])[0] + "_ringkasan.txt"
        with open(ringkasan, "w", encoding="utf-8") as f:
            f.write("\n".join(lines) + "\n")
        print("\n".join(lines))

    garis()
    print("REKAP (%d kapal):" % len(hasil))
    for h in hasil:
        if h["status"] == "OK":
            d = h["ringkasan"]
            print("  OK     %-20s %s  (%d peringatan)" % (d.get("kapal"), os.path.basename(h["output"]),
                                                       len(d.get("peringatan", []))))
        else:
            print("  GAGAL  %-20s lihat pesan di atas" % h["kode"])
    if not hasil:
        print("  Tidak ada Vessel Operation Report yang dikenali.")
    print("Ringkasan tiap kapal disimpan di folder 'hasil' (*_ringkasan.txt).")
    if hasattr(os, "startfile") and any(h["status"] == "OK" for h in hasil):
        os.startfile(HASIL)
    return 0 if any(h["status"] == "OK" for h in hasil) else 1


if __name__ == "__main__":
    sys.exit(main())
