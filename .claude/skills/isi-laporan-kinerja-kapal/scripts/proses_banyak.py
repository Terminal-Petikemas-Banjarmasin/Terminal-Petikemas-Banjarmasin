"""Isi Laporan Kinerja Kapal untuk banyak kapal sekaligus.

Semua file boleh dicampur dalam satu folder (atau subfolder):
- Vessel Operation Report dan Vessel Working List tiap kapal dipasangkan lewat kode
  voyage TOS (mis. MGON-0002): di Operation Report dari judulnya, di Working List dari
  kolom Carrier.
- PDF/Excel Vessel Voyage dan PDF Manning & Deployment dipakai bersama oleh semua kapal.

Contoh:
    python3 proses_banyak.py --template template.xlsm --sumber folder_masukan/ --out hasil/
"""

import argparse
import json
import os
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import isi_laporan as il  # noqa: E402


def kumpulkan_file(paths):
    """Daftar file .xlsm/.xlsx/.pdf dari file atau folder (rekursif), tanpa file kunci Excel ~$."""
    out = []
    for p in paths:
        if os.path.isdir(p):
            for root, _, names in os.walk(p):
                out += [os.path.join(root, n) for n in sorted(names)]
        else:
            out.append(p)
    return [f for f in out if not os.path.basename(f).startswith("~$")
            and f.lower().endswith((".xlsm", ".xlsx", ".pdf"))]


def kelompokkan(files):
    reports, worklists, bersama, tak_dikenal = {}, {}, [], []
    for f in files:
        low = f.lower()
        if low.endswith(".pdf"):
            bersama.append(f)
            continue
        if low.endswith(".xlsm"):
            continue
        try:
            kind, kode = il.kenali_xlsx(f)
        except Exception as e:  # noqa: BLE001
            tak_dikenal.append((f, "tidak bisa dibaca: %s" % e))
            continue
        if kind == "report":
            reports.setdefault(kode, []).append(f)
        elif kind == "worklist":
            worklists.setdefault(kode, []).append(f)
        elif kind == "voyage_xlsx":
            bersama.append(f)
        else:
            tak_dikenal.append((f, "bukan Operation Report / Working List / Vessel Voyage"))
    return reports, worklists, bersama, tak_dikenal


def terbaru(paths):
    return max(paths, key=os.path.getmtime)


def proses(template, files, out_dir, config=None, log=print):
    """Proses semua kapal. Hasil: daftar dict {kode, status, output, ringkasan, pesan}."""
    reports, worklists, bersama, tak_dikenal = kelompokkan(files)
    hasil = []
    for f, alasan in tak_dikenal:
        log("Dilewati: %s (%s)" % (os.path.basename(f), alasan))
    for kode in sorted(set(worklists) - set(reports), key=str):
        hasil.append({"kode": kode, "status": "GAGAL",
                      "pesan": "Vessel Working List %s ada, tetapi Vessel Operation Report-nya tidak ada"
                               % ", ".join(os.path.basename(p) for p in worklists[kode])})
    for kode in sorted(reports, key=str):
        rep = terbaru(reports[kode])
        if not worklists.get(kode):
            hasil.append({"kode": kode, "status": "GAGAL", "pesan":
                          "Vessel Working List untuk %s (%s) tidak ada" % (kode, os.path.basename(rep))})
            continue
        wl = terbaru(worklists[kode])
        catatan = []
        for jenis, semua, dipilih in (("Operation Report", reports[kode], rep),
                                      ("Working List", worklists[kode], wl)):
            if len(semua) > 1:
                catatan.append("Ada %d %s untuk %s; dipakai yang terbaru: %s" % (
                    len(semua), jenis, kode, os.path.basename(dipilih)))
        log("Memproses %s ..." % kode)
        fd, js = tempfile.mkstemp(suffix=".json")
        os.close(fd)
        cmd = [sys.executable, os.path.join(HERE, "isi_laporan.py"), "--template", template,
               "--sumber", rep, wl, *bersama, "--out", out_dir.rstrip("/\\") + os.sep,
               "--json-ringkasan", js]
        if config:
            cmd += ["--config", config]
        r = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8",
                           env=dict(os.environ, PYTHONIOENCODING="utf-8"))
        if r.returncode != 0:
            hasil.append({"kode": kode, "status": "GAGAL",
                          "pesan": (r.stderr or r.stdout).strip()[-1500:]})
        else:
            with open(js, encoding="utf-8") as f:
                ring = json.load(f)
            ring["peringatan"] = catatan + ring.get("peringatan", [])
            hasil.append({"kode": kode, "status": "OK", "output": ring["output"], "ringkasan": ring})
        os.remove(js)
    return hasil


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--template", required=True)
    ap.add_argument("--sumber", nargs="+", required=True, help="file dan/atau folder")
    ap.add_argument("--out", required=True, help="folder hasil")
    ap.add_argument("--config")
    ap.add_argument("--json-ringkasan", help="tulis daftar hasil semua kapal ke JSON")
    a = ap.parse_args()
    os.makedirs(a.out, exist_ok=True)
    hasil = proses(a.template, kumpulkan_file(a.sumber), a.out, a.config)
    for h in hasil:
        print("%-6s %-12s %s" % (h["status"], h["kode"], h.get("output") or h.get("pesan")))
    if a.json_ringkasan:
        with open(a.json_ringkasan, "w", encoding="utf-8") as f:
            json.dump(hasil, f, ensure_ascii=False, indent=2, default=str)
    if not any(h["status"] == "OK" for h in hasil):
        sys.exit(1)


if __name__ == "__main__":
    main()
