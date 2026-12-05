"""Tiruan macro MULAI2 (Module1) dari template Laporan Kinerja Kapal.

Macro aslinya, per menit dari ATB (Input Data!E13) sampai ATD (E16):
  * QCCWork: crane yang sedang dalam jam kerjanya -> "Work" (hijau)
  * CekNot : baris NOT/IDLE (Input Data!56:155) yang mencakup menit itu
             -> NOT1/NOT2/NOT3 (pink) atau IDLE (ungu); KAPAL -> semua crane
             + "ALL STOP" (merah)
  * irisan : jika semua crane yang bekerja sama-sama NOT/IDLE -> kolom G/H
Lalu menulis total ke Performance_Crane!G43, H43, G46:G48.

Logika di bawah sengaja dibuat sama persis dengan VBA, termasuk keanehannya
(mis. string gabungan "notidle" dibandingkan apa adanya, dan baris yang
tumpang tindih pada crane yang sama membuat irisan tidak terhitung).
"""

import datetime as dt

QC_COL = {"QC01": "C", "QC02": "D", "QC03": "E", "QC04": "F"}

# ColorIndex VBA -> style (cellXfs) yang sudah ada di template untuk warna itu
STYLE = {None: None, 27: 169, 38: 170, 3: 171, 4: 172, 26: 181}
STYLE_TANGGAL = 168  # numFmt dd-mm-yyy hh:mm

NOT_IDLE_3 = {"notnotidle", "notidlenot", "idlenotnot", "idleidlenot", "notidleidle", "idlenotidle"}
NOT_IDLE_4 = {"idleidleidlenot", "idleidlenotidle", "idleidlenotnot", "idlenotidleidle",
              "idlenotidlenot", "idlenotnotidle", "idlenotnotnot", "notidleidleidle",
              "notidleidlenot", "notidlenotidle", "notidlenotnot", "notnotidleidle",
              "notnotidlenot", "notnotnotidle"}


def validasi(atb, commence, complete, atd, cranes, notrows):
    """Port fungsi validasi(). cranes: [(kode, start, end)], notrows: baris 56.. berurutan."""
    if atd is None:
        return "ATD harus diisi, sementara disamakan dengan ETD"
    for code, qs, qe in cranes:
        for i, (grp, f, ns, ne) in enumerate(notrows):
            if f != code or ns is None:
                continue
            kol = 56 + i
            if grp == "NOT1" and ns > commence:
                return "cek waktu mulai NOT 1 melebihi waktu commence (kolom G %d)" % kol
            if grp in ("NOT2", "IDLE"):
                nama = "NOT 2" if grp == "NOT2" else "IDLE"
                if ns < qs:
                    return "cek waktu mulai %s sebelum startwork (kolom G %d)" % (nama, kol)
                if ns > qe:
                    return "cek waktu mulai %s setelah endwork (kolom G %d)" % (nama, kol)
                if ne > qe:
                    return "cek waktu selesai %s setelah endwork (kolom H %d)" % (nama, kol)
            if grp == "NOT3":
                if ns < atb:
                    return "cek waktu mulai NOT 3 sebelum ATB (kolom G %d)" % kol
                if ns > commence:
                    return "cek waktu mulai NOT 3 setelah commence (kolom G %d)" % kol
                if ne < complete:
                    return "cek waktu selesai NOT 3 sebelum complete (kolom H %d)" % kol
    return "OK"


def simulate(atb, atd, cranes, notrows):
    """Semua waktu berupa serial Excel (float) PERSIS seperti tersimpan di sel.

    cranes: [(kode QC0n, start, end)] sesuai baris 39..; notrows: [(grup, kode F, start, end)]
    sesuai baris 56..155. Hasil: dict rows (per menit) dan total menit.

    VBA: dateStart = DateAdd("n", 1, dateStart) berulang. Sisa pembulatan desimalnya ikut
    terbawa, sehingga menit di batas akhir kadang tidak terhitung. Ditiru dengan
    penjumlahan float berulang (diuji: identik dengan hasil macro di file contoh)."""
    tot = {"not": 0, "idle": 0, "notidle": 0, "irisan": 0}
    rows = []
    t = atb
    while t <= atd:
        cells = {}  # kolom -> [nilai, colorIndex]
        jml = 0
        for code, qs, qe in cranes:
            if qs is not None and qe is not None and qs <= t <= qe:
                col = QC_COL.get(code)
                if col:
                    cells[col] = ["Work", 4]
                jml += 1
        s = ""
        g = h = None
        for grp, f, ns, ne in notrows:
            if ns is None or ne is None or not (ns <= t <= ne):
                continue
            if f in QC_COL:
                col = QC_COL[f]
                c = cells.setdefault(col, [None, None])
                c[1] = 38
                if grp in ("NOT1", "NOT2", "NOT3", "IDLE"):
                    c[0] = grp
                if grp == "NOT2":
                    s += "not"
                elif grp == "IDLE":
                    s += "idle"
                    c[1] = 26
            elif f == "KAPAL":
                g = ["ALL STOP", 3]
                tot["irisan"] += 1
                for col in "CDEF":
                    c = cells.setdefault(col, [None, None])
                    c[1] = 38
                    if grp in ("NOT1", "NOT2", "NOT3", "IDLE"):
                        c[0] = grp
                    if grp == "IDLE":
                        c[1] = 3
                if grp == "NOT2":
                    s += "stopnot2"
                elif grp == "IDLE":
                    s += "stopidle"
        kind = None
        if jml == 1:
            kind = {"not": ("not", "NOT"), "idle": ("idle", "IDLE")}.get(s)
        elif jml == 2:
            kind = {"notnot": ("not", "ALL NOT"), "idleidle": ("idle", "ALL IDLE"),
                    "notidle": ("notidle", "NOT IDLE"), "idlenot": ("notidle", "NOT IDLE")}.get(s)
        elif jml == 3:
            if s == "notnotnot":
                kind = ("not", "ALL NOT")
            elif s == "idleidleidle":
                kind = ("idle", "ALL IDLE")
            elif s in NOT_IDLE_3:
                kind = ("notidle", "NOT IDLE")
        elif jml == 4:
            if s == "notnotnotnot":
                kind = ("not", "ALL NOT")
            elif s == "idleidleidleidle":
                kind = ("idle", "ALL IDLE")
            elif s in NOT_IDLE_4:
                kind = ("notidle", "NOT IDLE")
        if kind:
            tot[kind[0]] += 1
            g = [kind[1], 3]
            h = tot[kind[0]]
        rows.append({"t": t, "cells": cells, "G": g, "H": h, "I": jml})
        t += 1.0 / 1440
    return {"rows": rows, "tot": tot}


def format_number(x):
    """FormatNumber(x, 2) dengan regional Indonesia: 1.262,00"""
    s = "{:,.2f}".format(x)
    return s.replace(",", "_").replace(".", ",").replace("_", ".")


def apply(sheet, result, first_row=62, last_clear=5000):
    """Tulis hasil simulasi ke sheet Performance_Crane (objek xlsx_xml.Sheet)."""
    from xlsx_xml import col_to_num, num_to_col, NS
    rows = result["rows"]
    last = max(last_clear, first_row + len(rows) - 1)
    cols = [num_to_col(n) for n in range(col_to_num("B"), col_to_num("Z") + 1)]

    # Range("B61:Z5000").Clear lalu NumberFormat B62:B5000
    for r in range(61, last + 1):
        row = sheet._rows.get(r)
        if row is None:
            continue
        for c in row.findall("{%s}c" % NS):
            col = "".join(ch for ch in c.get("r") if ch.isalpha())
            if col in cols:
                for child in list(c):
                    c.remove(child)
                for k in ("t", "s", "cm"):
                    if k in c.attrib:
                        del c.attrib[k]
                if col == "B" and r >= first_row:
                    c.set("s", str(STYLE_TANGGAL))
    sheet.wb._dirty.add(sheet.part)

    for col, title in zip("BCDEFG", ["TANGGAL", "QCC01", "QCC02", "QCC03", "QCC04", "IRISAN"]):
        sheet.set(col + "61", title, style=STYLE[27])

    for i, rw in enumerate(rows):
        r = first_row + i
        sheet.set("B%d" % r, rw["t"], style=STYLE_TANGGAL)
        for col, (val, color) in sorted(rw["cells"].items()):
            sheet.set("%s%d" % (col, r), val, style=STYLE[color])
        if rw["G"]:
            sheet.set("G%d" % r, rw["G"][0], style=STYLE[rw["G"][1]])
        if rw["H"] is not None:
            sheet.set("H%d" % r, rw["H"])
        sheet.set("I%d" % r, rw["I"])

    tot = result["tot"]
    sheet.set("G43", round(tot["not"] / 60.0, 2))
    sheet.set("H43", round(tot["idle"] / 60.0, 2))
    sheet.set("G46", "%s Jam atau %s menit" % (format_number(tot["not"] / 60.0), format_number(tot["not"])))
    sheet.set("G47", "%s Jam atau %s menit" % (format_number(tot["idle"] / 60.0), format_number(tot["idle"])))
    sheet.set("G48", "%s Jam atau %s menit" % (format_number(tot["notidle"] / 60.0),
                                               format_number(tot["notidle"])))
