"""Menulis nilai sel langsung ke XML di dalam file .xlsx/.xlsm.

Library seperti openpyxl membuang bagian file yang tidak dikenalnya
(validasi data x14, conditional formatting x14, gambar WMF, dll.) saat
menyimpan. Modul ini hanya mengganti isi sel yang diminta dan menyalin
semua bagian lain apa adanya, sehingga macro, rumus, format, dan gambar
tetap utuh.

Hanya memakai pustaka bawaan Python (xml.etree), tanpa lxml, supaya bisa jalan di
Windows yang memblokir DLL tak bertanda tangan (Smart App Control).
"""

import datetime as _dt
import io
import posixpath
import re
import zipfile
import xml.etree.ElementTree as etree

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
XML_NS = "http://www.w3.org/XML/1998/namespace"
XML_SPACE = "{%s}space" % XML_NS
XML_DECL = b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'


_TMP = "zzdefaultns"


def _ns_decls(data):
    """Semua deklarasi namespace di dokumen, urut kemunculan: {prefix: uri}."""
    out = {}
    for _, (prefix, uri) in etree.iterparse(io.BytesIO(data), events=("start-ns",)):
        out.setdefault(prefix or "", uri)
    return out


def _serialize(root, decls):
    """Tulis elemen ke XML dengan prefix namespace asli.

    ElementTree hanya menulis deklarasi namespace yang dipakai nama elemen/atribut,
    padahal Excel juga butuh prefix yang hanya disebut di nilai atribut
    (mc:Ignorable="x14ac xr", Requires="x14"). Karena itu semua deklarasi asli
    ditambahkan lagi ke elemen root.
    """
    saved = dict(etree._namespace_map)
    try:
        etree._namespace_map.clear()
        etree._namespace_map[XML_NS] = "xml"
        used = {"xml", _TMP}
        default = decls.get("")
        if default:
            # default_namespace= milik ElementTree menolak atribut tanpa namespace,
            # jadi pakai prefix sementara lalu dibuang dari hasil tulisan
            etree._namespace_map[default] = _TMP
        for prefix, uri in decls.items():
            if not prefix or uri in etree._namespace_map:
                continue
            p, k = prefix, 2
            while p in used:
                p, k = "%s%d" % (prefix, k), k + 1
            etree._namespace_map[uri] = p
            used.add(p)
        body = etree.tostring(root, encoding="unicode")
    finally:
        etree._namespace_map.clear()
        etree._namespace_map.update(saved)
    if default:
        body = body.replace("<%s:" % _TMP, "<").replace("</%s:" % _TMP, "</")
        body = body.replace(' xmlns:%s="' % _TMP, ' xmlns="', 1)
    end = body.index(">")
    if body[end - 1] == "/":
        end -= 1
    head = body[:end]
    have = {m or "" for m in re.findall(r'\sxmlns(?::([\w.\-]+))?="', head)}
    extra = "".join(' xmlns%s="%s"' % (":" + p if p else "", u.replace("&", "&amp;").replace('"', "&quot;"))
                    for p, u in decls.items() if p not in have)
    return XML_DECL + (head + extra + body[end:]).encode("utf-8")

_EPOCH = _dt.datetime(1899, 12, 30)
_KEEP = object()


def col_to_num(col):
    n = 0
    for ch in col:
        n = n * 26 + (ord(ch) - 64)
    return n


def num_to_col(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def split_ref(ref):
    m = re.fullmatch(r"([A-Z]+)(\d+)", ref)
    if not m:
        raise ValueError("Alamat sel tidak valid: %r" % ref)
    return m.group(1), int(m.group(2))


def excel_serial(value):
    if isinstance(value, _dt.date) and not isinstance(value, _dt.datetime):
        value = _dt.datetime(value.year, value.month, value.day)
    delta = value - _EPOCH
    # Excel menyimpan angka dengan 15 digit signifikan
    return float("%.15g" % (delta.days + delta.seconds / 86400.0))


def _fmt_number(v):
    if isinstance(v, bool):
        return "1" if v else "0"
    if isinstance(v, int):
        return str(v)
    r = repr(float(v))
    return r[:-2] if r.endswith(".0") else r


class Workbook:
    """Buka paket xlsx/xlsm, ubah sel, lalu simpan ke file baru."""

    def __init__(self, path):
        self.path = path
        with zipfile.ZipFile(path) as z:
            self._infos = z.infolist()
            self._data = {i.filename: z.read(i.filename) for i in self._infos}
        self._trees = {}
        self._decls = {}
        self._dirty = set()
        self._removed = set()
        self._sheet_paths = self._map_sheets()

    def _map_sheets(self):
        wb = etree.fromstring(self._data["xl/workbook.xml"])
        rels = etree.fromstring(self._data["xl/_rels/workbook.xml.rels"])
        targets = {r.get("Id"): r.get("Target") for r in rels}
        out = {}
        for sh in wb.iter("{%s}sheet" % NS):
            target = targets[sh.get("{%s}id" % NS_R)]
            if target.startswith("/"):
                path = target.lstrip("/")
            else:
                path = posixpath.normpath(posixpath.join("xl", target))
            out[sh.get("name")] = path
        return out

    def _tree(self, part):
        if part not in self._trees:
            self._decls[part] = _ns_decls(self._data[part])
            self._trees[part] = etree.fromstring(self._data[part])
        return self._trees[part]

    def sheet(self, name):
        if name not in self._sheet_paths:
            raise KeyError("Sheet %r tidak ada di template" % name)
        return Sheet(self, self._sheet_paths[name])

    def finalize_for_recalc(self):
        """Buang calcChain dan minta Excel menghitung ulang semua rumus saat dibuka."""
        wb = self._tree("xl/workbook.xml")
        calc = wb.find("{%s}calcPr" % NS)
        if calc is None:
            calc = etree.SubElement(wb, "{%s}calcPr" % NS)
        calc.set("fullCalcOnLoad", "1")
        self._dirty.add("xl/workbook.xml")

        if "xl/calcChain.xml" in self._data:
            self._removed.add("xl/calcChain.xml")
            rels = self._tree("xl/_rels/workbook.xml.rels")
            for r in list(rels):
                if r.get("Target", "").endswith("calcChain.xml"):
                    rels.remove(r)
            self._dirty.add("xl/_rels/workbook.xml.rels")
            ct = self._tree("[Content_Types].xml")
            for o in list(ct):
                if o.get("PartName") == "/xl/calcChain.xml":
                    ct.remove(o)
            self._dirty.add("[Content_Types].xml")

    def save(self, out_path):
        self.finalize_for_recalc()
        with zipfile.ZipFile(out_path, "w") as z:
            for info in self._infos:
                name = info.filename
                if name in self._removed:
                    continue
                if name in self._dirty:
                    data = _serialize(self._trees[name], self._decls[name])
                else:
                    data = self._data[name]
                zi = zipfile.ZipInfo(name, date_time=info.date_time)
                zi.compress_type = info.compress_type
                zi.external_attr = info.external_attr
                z.writestr(zi, data)


    def rename_sheet(self, old, new):
        """Ganti nama sheet, termasuk rujukan di defined names dan docProps/app.xml."""
        if len(new) > 31 or re.search(r"[\\/?*\[\]:]", new):
            raise ValueError("Nama sheet tidak valid untuk Excel: %r" % new)
        wb = self._tree("xl/workbook.xml")
        for sh in wb.iter("{%s}sheet" % NS):
            if sh.get("name") == old:
                sh.set("name", new)
                break
        else:
            raise KeyError("Sheet %r tidak ada" % old)
        q_old, q_new = "'%s'!" % old.replace("'", "''"), "'%s'!" % new.replace("'", "''")
        for dn in wb.iter("{%s}definedName" % NS):
            if dn.text:
                dn.text = dn.text.replace(q_old, q_new).replace(old + "!", q_new)
        self._dirty.add("xl/workbook.xml")
        self._sheet_paths[new] = self._sheet_paths.pop(old)
        app = "docProps/app.xml"
        if app in self._data:
            root = self._tree(app)
            for el in root.iter():
                if el.text and old in el.text:
                    el.text = el.text.replace(old, new)
            self._dirty.add(app)


class Sheet:
    def __init__(self, wb, part):
        self.wb = wb
        self.part = part
        self.root = wb._tree(part)
        self.sheet_data = self.root.find("{%s}sheetData" % NS)
        self._rows = {int(r.get("r")): r for r in self.sheet_data.findall("{%s}row" % NS)}

    def _row(self, n):
        row = self._rows.get(n)
        if row is not None:
            return row
        row = etree.Element("{%s}row" % NS, r=str(n))
        later = [k for k in self._rows if k > n]
        if later:
            nxt = self._rows[min(later)]
            self.sheet_data.insert(list(self.sheet_data).index(nxt), row)
        else:
            self.sheet_data.append(row)
        self._rows[n] = row
        return row

    def _cell(self, ref):
        col, rown = split_ref(ref)
        row = self._row(rown)
        target = col_to_num(col)
        for c in row.findall("{%s}c" % NS):
            ccol, _ = split_ref(c.get("r"))
            cn = col_to_num(ccol)
            if cn == target:
                return c
            if cn > target:
                new = etree.Element("{%s}c" % NS, r=ref)
                row.insert(list(row).index(c), new)
                return new
        new = etree.SubElement(row, "{%s}c" % NS, r=ref)
        return new

    def has_formula(self, ref):
        col, rown = split_ref(ref)
        row = self._rows.get(rown)
        if row is None:
            return False
        for c in row.findall("{%s}c" % NS):
            if c.get("r") == ref:
                return c.find("{%s}f" % NS) is not None
        return False

    def set(self, ref, value, style=_KEEP):
        """Tulis nilai ke sel. Style sel (s=...) dipertahankan, kecuali style diberikan
        (indeks cellXfs, atau None untuk style default).

        value: None (kosongkan), angka, datetime, str, atau str diawali '='
        (rumus).
        """
        c = self._cell(ref)
        f = c.find("{%s}f" % NS)
        if f is not None and (f.get("ref") is not None or f.get("t") == "array"):
            raise ValueError(
                "Sel %s adalah induk shared/array formula; tidak boleh ditimpa" % ref)
        for child in list(c):
            c.remove(child)
        if "t" in c.attrib:
            del c.attrib["t"]
        if "cm" in c.attrib:
            del c.attrib["cm"]

        if style is not _KEEP:
            if style is None:
                c.attrib.pop("s", None)
            else:
                c.set("s", str(style))

        if value is None:
            pass
        elif isinstance(value, bool):  # juga untuk checkbox sel Excel
            c.set("t", "b")
            etree.SubElement(c, "{%s}v" % NS).text = "1" if value else "0"
        elif isinstance(value, str) and value.startswith("="):
            fe = etree.SubElement(c, "{%s}f" % NS)
            fe.text = value[1:]
        elif isinstance(value, (_dt.datetime, _dt.date)):
            etree.SubElement(c, "{%s}v" % NS).text = _fmt_number(excel_serial(value))
        elif isinstance(value, (int, float)):
            etree.SubElement(c, "{%s}v" % NS).text = _fmt_number(value)
        else:
            c.set("t", "inlineStr")
            is_ = etree.SubElement(c, "{%s}is" % NS)
            t = etree.SubElement(is_, "{%s}t" % NS)
            t.text = str(value)
            t.set(XML_SPACE, "preserve")
        self.wb._dirty.add(self.part)

    def set_row_height(self, n, height):
        """Atur tinggi baris (point)."""
        row = self._row(n)
        row.set("ht", ("%g" % height))
        row.set("customHeight", "1")
        self.wb._dirty.add(self.part)
