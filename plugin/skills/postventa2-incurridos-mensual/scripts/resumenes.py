"""Pestañas de totales del parcial dentro del archivo de Postventa, y pestañas de obra sin incurrido.

Lo usa paso3_archivo_postventa.py. Trabaja sobre el XML (clase Libro) porque el archivo no se puede abrir con openpyxl.
"""
import re

from lxml import etree

S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RI = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
CTP = "application/vnd.openxmlformats-officedocument.spreadsheetml."
T = lambda t: f"{{{S}}}{t}"  # noqa: E731
TOTALES = ("TOTAL", "INDIRECTOS", "TABLA RESUMEN OBRAS", "TOTAL INCURRIDO OBRAS")


def canon(e):
    return etree.tostring(etree.fromstring(etree.tostring(e)), method="c14n", exclusive=True)


# ------------------------------------------------------------------ quitar las del mes anterior

def borra_cache(libro, pc):
    for _, q in list(libro.rel(pc, "pivotCacheRecords")):
        libro.borra(q)
    rp = "xl/_rels/workbook.xml.rels"
    ids = [e.get("Id") for e in libro.xml(rp, False) if libro.destino(rp, e) == pc]
    g = libro.wb.find(T("pivotCaches"))
    for e in list(g):
        if e.get(RI) in ids:
            g.remove(e)
    libro.borra(pc)


def quita_totales(libro):
    """El archivo del mes anterior ya trae las pestañas de totales: fuera, con sus tablas, dinámicas y cachés."""
    fuera = [(n, e, p) for n, e, p in libro.sh if n.strip() in TOTALES]
    for n, e, ruta in fuera:
        i = [x for x, _, _ in libro.sh].index(n)
        for _, pt in list(libro.rel(ruta, "pivotTable")):
            pcs = [q for _, q in libro.rel(pt, "pivotCacheDefinition")]
            libro.borra(pt)
            for pc in pcs:
                borra_cache(libro, pc)
        for t in ("table", "comments", "vmlDrawing"):
            for _, q in list(libro.rel(ruta, t)):
                libro.borra(q)
        g = libro.wb.find(T("definedNames"))
        for d in list(g) if g is not None else []:
            k = d.get("localSheetId")
            if k is not None and int(k) == i:
                g.remove(d)
            elif k is not None and int(k) > i:
                d.set("localSheetId", str(int(k) - 1))
        e.getparent().remove(e)
        libro.tocados.add("xl/workbook.xml")
        libro.borra(ruta)
        libro.hojas()
    return [n for n, _, _ in fuera]


# ------------------------------------------------------------------ estilos

class Estilos:
    """Lleva estilos de un libro a otro sin duplicar los que ya están."""

    def __init__(self, a, b):
        self.a, self.b, self.m = a, b, {}
        self.vistos = {}
        fa, fb = a.find(T("numFmts")), b.find(T("numFmts"))
        if fa is None:
            fa = etree.Element(T("numFmts"))
            a.insert(0, fa)
        self.fa = fa
        self.nb = {int(e.get("numFmtId")): e.get("formatCode") for e in (fb if fb is not None else [])}

    def mete(self, grupo, e):
        g = self.a.find(T(grupo))
        if g is None:
            g = etree.SubElement(self.a, T(grupo))
        if grupo not in self.vistos:
            self.vistos[grupo] = {}
            for i, x in enumerate(g):
                self.vistos[grupo].setdefault(canon(x), i)
        c = canon(e)
        if c not in self.vistos[grupo]:
            g.append(etree.fromstring(etree.tostring(e)))
            self.vistos[grupo][c] = len(g) - 1
            g.set("count", str(len(g)))
        return self.vistos[grupo][c]

    def formato(self, i):
        if i < 164 or i not in self.nb:
            return i
        ya = {e.get("formatCode"): int(e.get("numFmtId")) for e in self.fa}
        if self.nb[i] not in ya:
            k = max([163, *ya.values()]) + 1
            etree.SubElement(self.fa, T("numFmt"), numFmtId=str(k), formatCode=self.nb[i])
            self.fa.set("count", str(len(self.fa)))
            return k
        return ya[self.nb[i]]

    def xf(self, i):
        i = int(i)
        if ("xf", i) not in self.m:
            e = etree.fromstring(etree.tostring(self.b.find(T("cellXfs"))[i]))
            for at, g in (("fontId", "fonts"), ("fillId", "fills"), ("borderId", "borders")):
                e.set(at, str(self.mete(g, self.b.find(T(g))[int(e.get(at, "0"))])))
            e.set("numFmtId", str(self.formato(int(e.get("numFmtId", "0")))))
            e.set("xfId", "0")
            for at in ("applyFont", "applyFill", "applyBorder", "applyNumberFormat", "applyAlignment"):
                e.set(at, "1")
            self.m["xf", i] = self.mete("cellXfs", e)
        return str(self.m["xf", i])

    def dxf(self, raiz):
        for e in raiz.iter():
            for k in list(e.attrib):
                if k.lower().endswith("dxfid"):
                    e.set(k, str(self.mete("dxfs", self.b.find(T("dxfs"))[int(e.get(k))])))


# ------------------------------------------------------------------ añadir las del parcial

def pon_totales(libro, parcial, Libro):
    """Copia al final las cuatro pestañas de totales del parcial, con sus tablas dinámicas. Sin las notas internas."""
    p = Libro(parcial)
    est = Estilos(libro.xml("xl/styles.xml"), p.xml("xl/styles.xml", False))
    libro.xml("xl/workbook.xml")
    puestas = []
    for nombre in TOTALES:
        n, _, ruta = next((x for x in p.sh if x[0].strip() == nombre), (None,) * 3)
        if not n:
            raise SystemExit(f"PARADA: el parcial no tiene la pestaña {nombre}.")
        x = p.xml(ruta, False)
        for e in x.iter(T("c"), T("row")):
            if e.get("s"):
                e.set("s", est.xf(e.get("s")))
            if e.get("t") == "s":                       # los textos van dentro de la celda
                v = p.texto(e)
                for q in list(e):
                    e.remove(q)
                e.set("t", "inlineStr")
                etree.SubElement(etree.SubElement(e, T("is")), T("t")).text = v
        for e in x.iter(T("col")):
            if e.get("style"):
                e.set("style", est.xf(e.get("style")))
        est.dxf(x)
        for v in x.iter(T("sheetView")):
            for k in ("topLeftCell", "tabSelected"):
                v.attrib.pop(k, None)
            for q in v.findall(T("selection")):
                q.set("activeCell", "A1")
                q.set("sqref", "A1")
        for t in ("legacyDrawing", "drawing"):          # notas de Control de Costes: no salen del detalle
            for e in x.findall(T(t)):
                x.remove(e)
        for e in x.iter(T("pageSetup")):
            e.attrib.pop(RI, None)
        nueva = libro.libre("xl/worksheets/sheet%d.xml")
        libro.pone(nueva, x, CTP + "worksheet+xml")
        for e, q in p.rel(ruta, "table"):
            t = p.xml(q, False)
            ids = [int(libro.xml(b, False).get("id")) for b in list(libro.b) if re.fullmatch(r"xl/tables/table\d+\.xml", b)]
            t.set("id", str(max([0, *ids]) + 1))
            est.dxf(t)
            nt = libro.libre("xl/tables/table%d.xml")
            libro.pone(nt, t, CTP + "table+xml")
            viejo, nuevo = e.get("Id"), libro.nueva_rel(nueva, "table", nt)
            for a in x.iter(T("tablePart")):
                if a.get(RI) == viejo:
                    a.set(RI, nuevo)
        for _, q in p.rel(ruta, "pivotTable"):
            pt, pc = p.xml(q, False), p.rel(q, "pivotCacheDefinition")[0][1]
            est.dxf(pt)
            nc = libro.libre("xl/pivotCache/pivotCacheDefinition%d.xml")
            d = p.xml(pc, False)
            libro.pone(nc, d, CTP + "pivotCacheDefinition+xml")
            nr = libro.libre("xl/pivotCache/pivotCacheRecords%d.xml")
            libro.pone(nr, p.xml(p.rel(pc, "pivotCacheRecords")[0][1], False), CTP + "pivotCacheRecords+xml")
            d.set(RI, libro.nueva_rel(nc, "pivotCacheRecords", nr))
            g = libro.wb.find(T("pivotCaches"))
            cid = str(max([0, *(int(c.get("cacheId")) for c in g)]) + 1)
            etree.SubElement(g, T("pivotCache"), {"cacheId": cid, RI: libro.nueva_rel("xl/workbook.xml", "pivotCacheDefinition", nc)})
            pt.set("cacheId", cid)
            np = libro.libre("xl/pivotTables/pivotTable%d.xml")
            libro.pone(np, pt, CTP + "pivotTable+xml")
            libro.nueva_rel(np, "pivotCacheDefinition", nc)
            libro.nueva_rel(nueva, "pivotTable", np)
        g = libro.wb.find(T("sheets"))
        etree.SubElement(g, T("sheet"), {"name": n, "sheetId": str(max(int(e.get("sheetId")) for e in g) + 1),
                                         RI: libro.nueva_rel("xl/workbook.xml", "worksheet", nueva)})
        libro.hojas()
        puestas.append(nombre)
    for k in list(est.a.find(T("fonts")).attrib):
        if "knownFonts" in k:
            del est.a.find(T("fonts")).attrib[k]
    return puestas


# ------------------------------------------------------------------ obras sin incurrido en el mes

def es_de_obra(n):
    return re.match(r"\d{4}", n) is not None


def vacia_oculta(libro, nombre, ruta, rellena, origen, cache_de, ref, ncol, mes_txt):
    """Pestaña de obra sin incurrido: sin líneas, repercusión, totales ni importes en su tabla. Conserva formato y fórmulas."""
    h = rellena(libro, nombre, ruta, [], mes_txt, dict(formulas_repuestas=[], en_el_limite_de_k=[]))
    pts = libro.rel(ruta, "pivotTable")
    zonas = []
    for _, pt in pts:
        (c1, f1), (c2, f2) = (ref(x) for x in libro.xml(pt, False).find(T("location")).get("ref").split(":"))
        zonas.append((ncol(c1) + 1, f1 + 1, ncol(c2), f2))
        pc = cache_de(libro, pt)
        if origen(libro, pc) not in (nombre, None):
            continue
        d = libro.xml(pc)
        d.set("refreshOnLoad", "1")
        for _, q in list(libro.rel(pc, "pivotCacheRecords")):
            libro.borra(q)
            d.attrib.pop(RI, None)
            d.attrib.pop("recordCount", None)
            d.set("saveData", "0")
    if not pts:
        zonas = [(ncol("S"), 7, ncol("V"), 200)]        # el cuadro lateral está pegado como valores
    for a, f1, b, f2 in zonas:
        for r in range(f1, f2 + 1):
            for c in h.f.get(r, []):
                v = c.find(T("v"))
                if a <= ncol(ref(c.get("r"))[0]) <= b and c.get("t") is None and v is not None and c.find(T("f")) is None:
                    v.text = "0"
    return h


__all__ = ["quita_totales", "pon_totales", "vacia_oculta", "es_de_obra", "TOTALES"]
