"""Paso 3. Vuelca el parcial del mes en el archivo de Postventa (el de Ana Belén).

  python paso3_archivo_postventa.py --parcial <parcial>.xlsx --archivo <archivo del mes anterior>.xlsx \
      --salida "2026.11 POSTVENTA_DETALLE COSTE INCURRIDO.xlsx" --mes 2026-11 [--informe informe3.json]

El archivo tiene unas 140 pestañas y casi 190 tablas dinámicas. openpyxl y LibreOffice lo estropean
(gráficos, consultas, dinámicas), así que se edita el XML por dentro y solo se toca lo necesario.

Es el único archivo que sale del parcial: lleva al final TOTAL, INDIRECTOS, TABLA RESUMEN OBRAS y TOTAL INCURRIDO OBRAS,
y las obras sin incurrido en el mes quedan ocultas y sin datos.
"""
import argparse
import copy
import datetime as dt
import posixpath
import re
import uuid
import zipfile

import openpyxl
from lxml import etree

from comun import NUEVO, AJUSTE, MESES, escribe_json, nk, para, pestanas, r2, valor  # noqa: F401
import json
from resumenes import es_de_obra, pon_totales, quita_totales, vacia_oculta

S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
PR = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
TR = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
CTP = "application/vnd.openxmlformats-officedocument.spreadsheetml."
XUID = "{http://schemas.microsoft.com/office/spreadsheetml/2014/revision}uid"
T = lambda t: f"{{{S}}}{t}"  # noqa: E731
ES_PV = re.compile(r"\d+\w*?[-_]?PV")
COLS = "BCDEFGHIJ"
PRIMERA = 8


def ncol(c):
    n = 0
    for x in c:
        n = n * 26 + ord(x) - 64
    return n


def lcol(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def ref(r):
    m = re.fullmatch(r"([A-Z]+)(\d+)", r)
    return m[1], int(m[2])


class Libro:
    def __init__(self, path):
        z = zipfile.ZipFile(path)
        self.orden = [i.filename for i in z.infolist()]
        self.b = {n: z.read(n) for n in self.orden}
        self.x, self.tocados = {}, set()
        if "xl/workbook.xml" not in self.b:
            para("el archivo de Postventa no es un .xlsx válido.")
        if "xl/calcChain.xml" in self.b:          # Excel la rehace sola al abrir
            self.borra("xl/calcChain.xml")
        self.ss = []                              # un libro de openpyxl lleva los textos dentro de las celdas
        if "xl/sharedStrings.xml" in self.b:
            self.ss = ["".join(t.text or "" for t in si.iter(T("t"))) for si in self.xml("xl/sharedStrings.xml", False)]
        self.hojas()

    def xml(self, p, escribe=True):
        if p not in self.x:
            self.x[p] = etree.fromstring(self.b[p])
        if escribe:
            self.tocados.add(p)
        return self.x[p]

    def pone(self, p, root, tipo=None):
        self.x[p] = root
        self.tocados.add(p)
        if p not in self.b:
            self.b[p] = b""
            self.orden.append(p)
            ct = self.xml("[Content_Types].xml")
            if tipo:
                etree.SubElement(ct, f"{{{CT}}}Override", PartName="/" + p, ContentType=tipo)

    def borra(self, p):
        self.b.pop(p, None)
        self.x.pop(p, None)
        self.tocados.discard(p)
        if p in self.orden:
            self.orden.remove(p)
        ct = self.xml("[Content_Types].xml")
        for e in list(ct):
            if e.get("PartName") == "/" + p:
                ct.remove(e)
        rp = self.prels(p)
        if rp in self.b:
            self.b.pop(rp)
            self.x.pop(rp, None)
            self.tocados.discard(rp)
            self.orden.remove(rp)
        for q in [q for q in self.b if q.endswith(".rels")]:
            if posixpath.basename(p).encode() in self.b[q] or q in self.x:
                root = self.xml(q, False)
                for e in list(root):
                    if self.destino(q, e) == p:
                        root.remove(e)
                        self.tocados.add(q)

    @staticmethod
    def prels(p):
        d, f = posixpath.split(p)
        return f"{d}/_rels/{f}.rels"

    @staticmethod
    def destino(rp, e):
        if e.get("TargetMode") == "External":
            return None
        base = posixpath.dirname(posixpath.dirname(rp))
        t = e.get("Target")
        return t.lstrip("/") if t.startswith("/") else posixpath.normpath(posixpath.join(base, t))

    def rel(self, p, tipo):
        """Partes enlazadas de un tipo (pivotTable, pivotCacheDefinition...): [(elemento, destino)]."""
        rp = self.prels(p)
        if rp not in self.b:
            return []
        return [(e, self.destino(rp, e)) for e in self.xml(rp, False) if e.get("Type") == TR + tipo]

    def nueva_rel(self, p, tipo, destino):
        rp = self.prels(p)
        if rp not in self.b:
            self.pone(rp, etree.Element(f"{{{PR}}}Relationships", nsmap={None: PR}))
        root = self.xml(rp)
        ids = {e.get("Id") for e in root}
        i = next(f"rId{n}" for n in range(1, 10000) if f"rId{n}" not in ids)
        etree.SubElement(root, f"{{{PR}}}Relationship", Id=i, Type=TR + tipo,
                         Target=posixpath.relpath(destino, posixpath.dirname(p)))
        return i

    def libre(self, patron):
        return patron % next(n for n in range(1, 100000) if patron % n not in self.b)

    def hojas(self):
        self.wb = self.xml("xl/workbook.xml")
        rl = {e.get("Id"): self.destino("xl/_rels/workbook.xml.rels", e) for e in self.xml("xl/_rels/workbook.xml.rels", False)}
        self.sh = [(s.get("name"), s, rl[s.get(RID)]) for s in self.wb.iter(T("sheet"))]
        self.ruta = {n: p for n, _, p in self.sh}
        self.cache = {rl[c.get(RID)]: c.get("cacheId") for c in self.wb.iter(T("pivotCache"))}

    def texto(self, c):
        if c is None:
            return None
        if c.get("t") == "s":
            return self.ss[int(c.findtext(T("v")))]
        if c.get("t") == "inlineStr":
            return "".join(t.text or "" for t in c.iter(T("t")))
        return c.findtext(T("v"))

    def guarda(self, path):
        for p in self.tocados:
            if p in self.b:
                self.b[p] = etree.tostring(self.x[p], xml_declaration=True, encoding="UTF-8", standalone=True)
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as z:
            for n in self.orden:
                z.writestr(n, self.b[n])


class Hoja:
    def __init__(self, libro, ruta):
        self.l, self.ruta, self.root = libro, ruta, libro.xml(ruta)
        self.sd = self.root.find(T("sheetData"))
        self.f = {int(r.get("r")): r for r in self.sd}

    def fila(self, n):
        if n not in self.f:
            r = etree.Element(T("row"), r=str(n))
            sig = next((q for q in sorted(self.f) if q > n), None)
            self.sd.append(r) if sig is None else self.f[sig].addprevious(r)
            self.f[n] = r
        return self.f[n]

    def celda(self, a, crea=True):
        c, n = ref(a)
        if not crea and n not in self.f:
            return None
        r = self.fila(n)
        for e in r:
            k = ncol(ref(e.get("r"))[0])
            if k == ncol(c):
                return e
            if k > ncol(c):
                if not crea:
                    return None
                x = etree.Element(T("c"), r=a)
                e.addprevious(x)
                r.attrib.pop("spans", None)
                return x
        if not crea:
            return None
        r.attrib.pop("spans", None)
        return etree.SubElement(r, T("c"), r=a)

    def pon(self, a, v=None, f=None, s=None, fattr=None):
        c = self.celda(a)
        for e in list(c):
            c.remove(e)
        c.attrib.pop("t", None)
        if s is not None:
            c.set("s", s)
        if f is not None or fattr:
            e = etree.SubElement(c, T("f"), **(fattr or {}))
            e.text = f
        if v is None:
            return c
        if isinstance(v, dt.datetime):
            v = (v - dt.datetime(1899, 12, 30)).days
        if isinstance(v, (int, float)):
            etree.SubElement(c, T("v")).text = repr(r8(v))
        else:
            c.set("t", "inlineStr")
            t = etree.SubElement(etree.SubElement(c, T("is")), T("t"))
            t.text = str(v)
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        return c

    def estilo(self, a):
        c = self.celda(a, False)
        return c.get("s") if c is not None else None


def r8(v):
    v = round(float(v), 8)
    return int(v) if v == int(v) else v


# ------------------------------------------------------------------ datos de cada obra

FORM = {"L": "IF(M{r}=0,H{r},0)",
        "N": 'IF(OR(K{r}="Ruesma postventa",K{r}="Ruesma obra",K{r}="Propiedad"),1,IF(L{r}<=2000,1.45,IF(L{r}<=10000,1.35,1.25)))',
        "O": "+L{r}*(N{r}-1)", "P": "+L{r}+M{r}+O{r}"}


def k_por_tramo(cd):
    return 1.45 if cd <= 2000 else 1.35 if cd <= 10000 else 1.25


def rellena(libro, nombre, ruta, lineas, mes_txt, rep, partida=None):
    """Cambia las líneas del mes anterior por las del parcial y deja sanas las fórmulas L, N, O y P."""
    h = Hoja(libro, ruta)
    if h.l.texto(h.celda("B6", False)) != "Fecha" or (h.l.texto(h.celda("K6", False)) or "").upper() != "REPERCUSION":
        para(f"{nombre} no tiene la cabecera esperada en la fila 6 (Fecha … REPERCUSION).")
    n, fin = len(lineas), PRIMERA - 1
    con_datos, fija = [], {c: [] for c in "LNOP"}
    si = 0
    for r, fila in h.f.items():
        for c in fila:
            f = c.find(T("f"))
            if f is not None and f.get("si"):
                si = max(si, int(f.get("si")) + 1)
            if r < PRIMERA:
                continue
            col = ref(c.get("r"))[0]
            if col in "LNOP":
                if f is not None:
                    fin = max(fin, r)
                elif c.find(T("v")) is not None:
                    fija[col].append(r)
            if col == "H" and c.find(T("v")) is not None:
                con_datos.append(r)
    ult = max(con_datos or [PRIMERA])
    for col, rs in fija.items():
        rs = [r for r in rs if r <= max(ult, PRIMERA + n - 1)]
        if rs:
            rep["formulas_repuestas"].append(dict(pestana=nombre, columna={"L": "CD", "N": "k", "O": "INDIRECTO REPERCUTIDO",
                                                  "P": "TOTAL"}[col], filas=len(rs), desde=min(rs), hasta=max(rs)))
    fin = max(fin, PRIMERA + n + 50)
    est = {c: h.estilo(f"{c}{PRIMERA}") for c in COLS + "KLMNOP"}

    # restos sueltos por debajo de las líneas: SUM(M8:M10000) los sumaría al mes nuevo
    quita = 0.0
    for r, fila in h.f.items():
        if r > max(ult, PRIMERA + n - 1):
            for c in fila:
                if ref(c.get("r"))[0] in tuple(COLS + "KM") and c.find(T("f")) is None and len(c):
                    if ref(c.get("r"))[0] == "M" and c.get("t") is None and c.findtext(T("v")):
                        quita += float(c.findtext(T("v")))
                    for e in list(c):
                        c.remove(e)
                    c.attrib.pop("t", None)
    if abs(quita) >= 0.005:
        rep.setdefault("restos_borrados_en_CI", []).append(dict(pestana=nombre, importe=r2(quita)))

    tot = dict(H=0.0, L=0.0, M=0.0, O=0.0, P=0.0)
    for i in range(fin - PRIMERA + 1):
        r = PRIMERA + i
        x = lineas[i] if i < n else None
        if x or r in con_datos or r <= ult:
            fila = h.fila(r)
            fila.attrib.pop("hidden", None)
            vals = [x["fecha"], x["codigo"], x["entidad"], x["desc"], x["cantidad"], x["precio"], x["importe"],
                    x["tipo"], x["obra"]] if x else [None] * 9
            for c, v in zip(COLS, vals):
                h.pon(f"{c}{r}", v, s=est[c])
            ind = bool(x) and str(x["tipo"]).startswith("IND_")
            h.pon(f"K{r}", None, s=est["K"])                      # la REPERCUSIÓN la pone Postventa
            h.pon(f"M{r}", x["importe"] if ind else None, s=est["M"])
        else:
            ind = False
        cd = x["importe"] if x and not ind else 0.0
        k = k_por_tramo(cd)
        v = dict(L=cd, N=k, O=cd * (k - 1), P=(x["importe"] if x else 0.0) + cd * (k - 1))
        for j, c in enumerate("LNOP"):
            at = dict(t="shared", si=str(si + j))
            if i == 0:
                at["ref"] = f"{c}{PRIMERA}:{c}{fin}"
            h.pon(f"{c}{r}", v[c], f=FORM[c].format(r=r) if i == 0 else None, s=est[c], fattr=at)
        if x:
            tot["H"] += x["importe"]
            tot["M"] += x["importe"] if ind else 0
            for c in "LOP":
                tot[c] += v[c]
            if cd in (2000, 10000):
                rep["en_el_limite_de_k"].append(dict(pestana=nombre, codigo=x["codigo"], importe=cd, k=k))
    for c, v in tot.items():
        e = h.celda(f"{c}7", False)
        if e is not None and e.find(T("f")) is not None:
            vv = e.find(T("v"))
            (vv if vv is not None else etree.SubElement(e, T("v"))).text = repr(r8(v))
    af = h.root.find(T("autoFilter"))
    if af is not None:
        for e in list(af):
            af.remove(e)
    cab = (h.l.texto(h.celda("A5", False)) or "").split("\n")
    h.pon("A5", f"Parcial {mes_txt} (documentos nuevos)\n" + (f"Capítulos-Partidas {partida}" if partida else cab[1] if len(cab) > 1 else "Capítulos-Partidas "))
    d = h.root.find(T("dimension"))
    if d is not None and ":" in d.get("ref"):
        c, u = ref(d.get("ref").split(":")[1])
        d.set("ref", f"A1:{c}{max(u, fin)}")
    return h


# ------------------------------------------------------------------ tablas dinámicas

def pivote(libro, ruta_hoja):
    p = libro.rel(ruta_hoja, "pivotTable")
    return p[0][1] if p else None


def cache_de(libro, pt):
    return libro.rel(pt, "pivotCacheDefinition")[0][1]


def origen(libro, pc):
    w = libro.xml(pc, False).find(f".//{T('worksheetSource')}")
    return w.get("sheet") if w is not None else None


def clona_pivote(libro, pt, ruta_hoja, celda, nombre):
    """Copia una tabla dinámica en otra hoja o posición, leyendo de la misma caché."""
    root = copy.deepcopy(libro.xml(pt, False))
    loc = root.find(T("location"))
    (c1, f1), (c2, f2) = (ref(x) for x in loc.get("ref").split(":"))
    c, f = ref(celda)
    loc.set("ref", f"{c}{f}:{lcol(ncol(c) + ncol(c2) - ncol(c1))}{f + f2 - f1}")
    root.set("name", nombre)
    if root.get(XUID):
        root.set(XUID, "{" + str(uuid.uuid4()).upper() + "}")
    np = libro.libre("xl/pivotTables/pivotTable%d.xml")
    libro.pone(np, root, CTP + "pivotTable+xml")
    libro.nueva_rel(np, "pivotCacheDefinition", cache_de(libro, pt))
    libro.nueva_rel(ruta_hoja, "pivotTable", np)
    return np


def dinamica_propia(libro, modelo, nombre, ruta):
    """Tabla dinámica con su propia caché para una pestaña, copiada de la de otra obra."""
    pt = pivote(libro, libro.ruta[modelo])
    pc = cache_de(libro, pt)
    cdef = copy.deepcopy(libro.xml(pc, False))
    cdef.find(f".//{T('worksheetSource')}").set("sheet", nombre)
    cdef.set("refreshOnLoad", "1")
    if cdef.get(XUID):
        cdef.set(XUID, "{" + str(uuid.uuid4()).upper() + "}")
    npc = libro.libre("xl/pivotCache/pivotCacheDefinition%d.xml")
    libro.pone(npc, cdef, CTP + "pivotCacheDefinition+xml")
    rec = libro.rel(pc, "pivotCacheRecords")
    if rec:
        nr = libro.libre("xl/pivotCache/pivotCacheRecords%d.xml")
        libro.pone(nr, copy.deepcopy(libro.xml(rec[0][1], False)), CTP + "pivotCacheRecords+xml")
        cdef.set(RID, libro.nueva_rel(npc, "pivotCacheRecords", nr))
    cid = str(max(int(v) for v in libro.cache.values()) + 1)
    etree.SubElement(libro.wb.find(T("pivotCaches")), T("pivotCache"),
                     {"cacheId": cid, RID: libro.nueva_rel("xl/workbook.xml", "pivotCacheDefinition", npc)})
    libro.cache[npc] = cid
    npt = clona_pivote(libro, pt, ruta, libro.xml(pt, False).find(T("location")).get("ref").split(":")[0], "TablaDinámica2")
    libro.xml(npt).set("cacheId", cid)
    for e, _ in libro.rel(npt, "pivotCacheDefinition"):
        e.set("Target", posixpath.relpath(npc, "xl/pivotTables"))


def pestana_nueva(libro, modelo, nombre, rotulo):
    """Pestaña nueva para una obra: copia una existente con su tabla dinámica y su caché."""
    rm = libro.ruta[modelo]
    root = copy.deepcopy(libro.xml(rm, False))
    root.attrib.pop(XUID, None)
    for t in ("legacyDrawing", "legacyDrawingHF", "drawing", "extLst"):
        for e in root.findall(T(t)):
            root.remove(e)
    for e in root.iter(T("pageSetup")):
        e.attrib.pop(RID, None)
    ruta = libro.libre("xl/worksheets/sheet%d.xml")
    libro.pone(ruta, root, CTP + "worksheet+xml")
    dinamica_propia(libro, modelo, nombre, ruta)
    # en el libro, en su orden
    hojas = libro.wb.find(T("sheets"))
    pos = next((i for i, s in enumerate(hojas) if i > 3 and ES_PV.fullmatch(s.get("name")) and s.get("name") > nombre), len(hojas))
    s = etree.Element(T("sheet"), {"name": nombre, "sheetId": str(max(int(e.get("sheetId")) for e in hojas) + 1),
                                   RID: libro.nueva_rel("xl/workbook.xml", "worksheet", ruta)})
    hojas.insert(pos, s)
    for d in libro.wb.iter(T("definedName")):
        if d.get("localSheetId") and int(d.get("localSheetId")) >= pos:
            d.set("localSheetId", str(int(d.get("localSheetId")) + 1))
    libro.hojas()
    Hoja(libro, ruta).pon("A7", f"      {rotulo}")
    return ruta


# ------------------------------------------------------------------ IMPRIMIR y RESUMEN

def desplaza(libro, nombre, h, desde, d):
    """Baja d filas todo lo que hay a partir de una fila (los bloques INCURRIDO TEÓRICO / REAL)."""
    def mueve(txt):
        return re.sub(r"(\$?[A-Z]{1,3}\$?)(\d+)", lambda m: m[1] + str(int(m[2]) + (d if int(m[2]) >= desde else 0)), txt)
    for r in sorted(h.f, reverse=True):
        if r < desde:
            continue
        fila = h.f.pop(r)
        fila.set("r", str(r + d))
        for c in fila:
            cc, _ = ref(c.get("r"))
            c.set("r", f"{cc}{r + d}")
        h.f[r + d] = fila
    for fila in h.f.values():
        for f in fila.iter(T("f")):
            if f.text:
                f.text = mueve(f.text)
            if f.get("ref"):
                f.set("ref", mueve(f.get("ref")))
    for m in h.root.iter(T("mergeCell")):
        m.set("ref", mueve(m.get("ref")))
    dim = h.root.find(T("dimension"))
    if dim is not None:
        dim.set("ref", mueve(dim.get("ref")))
    i = [n for n, _, _ in libro.sh].index(nombre)
    for dn in libro.wb.iter(T("definedName")):
        if dn.get("name") == "_xlnm.Print_Area" and dn.get("localSheetId") == str(i):
            hoja, rango = dn.text.rsplit("!", 1)
            dn.text = f"{hoja}!" + mueve(rango)


def bloque_manual(h):
    """Filas de los cuadros INCURRIDO TEÓRICO / REAL de la hoja."""
    out = []
    for r, fila in h.f.items():
        for c in fila:
            if re.match(r"INCURRIDO (TE|REAL)", (h.l.texto(c) or "").upper()) if c.get("t") else False:
                out.append(r)
    return sorted(set(out))


def resumen(libro, nombre, activas, rotulos, rep):
    """Cada obra del mes con su título y su tabla dinámica; las que salen dejan el hueco a las que entran."""
    ruta = libro.ruta[nombre]
    h = Hoja(libro, ruta)
    huecos = []
    for e, pt in libro.rel(ruta, "pivotTable"):
        loc = libro.xml(pt, False).find(T("location")).get("ref")
        (c, f), (c2, f2) = (ref(x) for x in loc.split(":"))
        ct = lcol(ncol(c) - 1)
        huecos.append(dict(pt=pt, hoja=origen(libro, cache_de(libro, pt)), col=c, fila=f, col2=c2, fin=f2, ct=ct,
                           nombre=libro.xml(pt, False).get("name")))
    huecos.sort(key=lambda x: (ncol(x["col"]), x["fila"]))
    estilos = {}
    m = huecos[0]
    for j in range(ncol(m["col"]) - 1, ncol(m["col2"]) + 1):
        for i, nomf in ((-1, "t"), (0, "c"), (1, "d"), (m["fin"] - m["fila"], "g")):
            estilos[nomf, j - ncol(m["col"])] = h.estilo(f"{lcol(j)}{m['fila'] + i}")

    def vacia(x, titulo):
        for r in range(x["fila"], x["fin"] + 1):
            for j in range(ncol(x["col"]), ncol(x["col2"]) + 1):
                if h.celda(f"{lcol(j)}{r}", False) is not None:
                    h.pon(f"{lcol(j)}{r}", None)
        if titulo:
            h.pon(f"{x['ct']}{x['fila'] - 1}", None)

    def ocupa(x, hoja):
        pt = pivote(libro, libro.ruta[hoja])
        x["pt"] = clona_pivote(libro, pt, ruta, f"{x['col']}{x['fila']}", x["nombre"])
        x["hoja"] = hoja
        loc = libro.xml(x["pt"], False).find(T("location")).get("ref")
        x["fin"] = ref(loc.split(":")[1])[1]
        h.pon(f"{x['ct']}{x['fila'] - 1}", rotulos[hoja],
              s=h.estilo(f"{x['ct']}{x['fila'] - 1}") or estilos["t", -1])

    quedan = [x for x in huecos if x["hoja"] in activas]
    libres = [x for x in huecos if x["hoja"] not in activas]
    entran = sorted(set(activas) - {x["hoja"] for x in quedan})
    rep["salen"] = sorted({x["hoja"] for x in libres})
    for x in libres:
        libro.borra(x["pt"])
        vacia(x, True)
    usados = list(quedan)
    for hoja in list(entran):
        if not libres:
            break
        x = libres.pop(0)
        entran.remove(hoja)
        ocupa(x, hoja)
        usados.append(x)
    # huecos que quedaron vacíos otros meses (menos obras que sitios)
    nombres = {x["nombre"] for x in huecos}

    def otro_nombre():
        nn = next(f"TablaDinámica{i}" for i in range(100, 9999) if f"TablaDinámica{i}" not in nombres)
        nombres.add(nn)
        return nn

    for c, c2, ct in sorted({(x["col"], x["col2"], x["ct"]) for x in huecos}, key=lambda q: ncol(q[0])):
        suyos = sorted((x for x in usados if x["col"] == c), key=lambda x: x["fila"])
        fin = 8
        for x in suyos:
            while entran and x["fila"] - fin >= 10:      # cabe un título, la tabla y su aire
                y = dict(col=c, col2=c2, ct=ct, fila=fin + 4, fin=fin + 6, nombre=otro_nombre())
                ocupa(y, entran.pop(0))
                usados.append(y)
                fin = y["fin"]
                rep["huecos_recuperados"] = rep.get("huecos_recuperados", 0) + 1
            fin = x["fin"]
    # huecos nuevos al final, bajando los cuadros manuales si hace falta
    if entran:
        tope = min(bloque_manual(h) or [10 ** 6])
        cols = sorted({(x["col"], x["col2"], x["ct"]) for x in huecos}, key=lambda c: ncol(c[0]))
        fondo = {c: max([y["fin"] for y in usados if y["col"] == c[0]] or [11]) for c in cols}
        nuevos = []
        for hoja in entran:
            c = min(cols, key=lambda q: fondo[q])
            f = fondo[c] + 4                      # título una fila antes
            nuevos.append((hoja, dict(col=c[0], col2=c[1], ct=c[2], fila=f, fin=f + 2, nombre=otro_nombre())))
            fondo[c] = f + 4
        falta = max(fondo.values()) + 2 - tope
        if falta > 0 and tope < 10 ** 6:
            desplaza(libro, nombre, h, tope, falta)
        for hoja, x in nuevos:
            ocupa(x, hoja)
            usados.append(x)
        rep["huecos_nuevos"] = len(nuevos)
    for x in libres:
        rep.setdefault("huecos_vacios", []).append(f"{x['ct']}{x['fila'] - 1}")

    # lo que se ve hasta que Excel refresca: la cabecera y ceros, nunca las cifras del mes anterior
    for x in usados:
        for j in range(ncol(x["col"]), ncol(x["col2"]) + 1):
            k = j - ncol(x["col"])
            for r in range(x["fila"], x["fin"] + 1):
                a = f"{lcol(j)}{r}"
                que = "c" if r == x["fila"] else "g" if r == x["fin"] else "d"
                txt = (["Etiquetas de fila", "Suma de CD", "Suma de CI", "Suma de INDIRECTO REPERCUTIDO", "Suma de TOTAL"][k]
                       if que == "c" else ("Total general" if que == "g" else " ") if k == 0 else None)
                h.pon(a, txt, s=h.estilo(a) or estilos[que, k])
    for r0 in bloque_manual(h):
        for r in range(r0, r0 + 6):
            for c in h.f.get(r, []):
                f, v = c.find(T("f")), c.find(T("v"))
                if f is not None and v is not None:
                    v.text = "0"
                elif f is None and v is not None and not c.get("t"):
                    c.remove(v)
                    rep["importes_manuales_vaciados"] = rep.get("importes_manuales_vaciados", 0) + 1
    rep["obras"] = len(usados)
    return h


# ------------------------------------------------------------------ principal

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--parcial", required=True)
    ap.add_argument("--archivo", required=True)
    ap.add_argument("--salida", required=True)
    ap.add_argument("--mes", required=True, help="AAAA-MM")
    ap.add_argument("--informe", default="informe_paso3.json")
    a = ap.parse_args()
    anio, mm = map(int, a.mes.split("-"))
    mes_txt = f"{MESES[mm - 1]} {anio}"
    rep = dict(formulas_repuestas=[], en_el_limite_de_k=[], pestanas_nuevas=[], pestanas_reabiertas=[], avisos=[])

    pwb = openpyxl.load_workbook(a.parcial)
    par = pestanas(pwb)
    for k, p in par.items():
        if f"Parcial {mes_txt}" not in str(p.ws.cell(5, 1).value):
            para(f"{p.ws.title} del parcial no es de {mes_txt}: pone «{str(p.ws.cell(5, 1).value).splitlines()[0]}».")
    libro = Libro(a.archivo)
    rep["totales_sustituidos"] = quita_totales(libro)
    for x in ("IMPRIMIR", "RESUMEN"):
        if x not in libro.ruta:
            para(f"el archivo de Postventa no tiene la pestaña {x}.")

    # ¿qué pestaña del archivo es cada obra?
    info = {}
    for n, e, ruta in libro.sh:
        if ES_PV.fullmatch(n):
            h = Hoja(libro, ruta)
            libro.tocados.discard(ruta)
            rot = (libro.texto(h.celda("A7", False)) or "").split("·")[0]
            fs = [float(c.findtext(T("v"))) for r, f in h.f.items() if r >= PRIMERA for c in f
                  if c.get("r") == f"B{r}" and not c.get("t") and c.findtext(T("v"))]
            info[n] = dict(rot=nk(rot) if rot.strip() else "", ult=max(fs or [0]), vis=e.get("state", "visible") == "visible")
    destino = {}
    for k, p in par.items():
        t = nk(p.ws.title)
        c = [n for n, i in info.items() if nk(n) == t or i["rot"] == k or nk(re.sub(r"[-_]?PV$", "", n)) == k]
        c.sort(key=lambda n: (info[n]["vis"], info[n]["ult"], nk(n) == t), reverse=True)
        if c:
            destino[k] = c[0]
            if len(c) > 1:
                rep["avisos"].append(f"La obra {p.partida} tiene varias pestañas ({', '.join(c)}); uso {c[0]}, la última con datos.")
    if len(set(destino.values())) != len(destino):
        para("dos obras del parcial apuntan a la misma pestaña del archivo de Postventa.")

    rotulos = {}
    modelo = next((n for n in ("0542PV", "0695PV") if n in libro.ruta), None) or next(
        n for n, i in info.items() if pivote(libro, libro.ruta[n]))
    if not pivote(libro, libro.ruta[modelo]):
        modelo = next(n for n, i in info.items() if pivote(libro, libro.ruta[n]))
    for k in sorted(set(par) - set(destino)):
        p = par[k]
        n = p.ws.title
        pestana_nueva(libro, modelo, n, p.rotulo.strip())
        destino[k] = n
        rep["pestanas_nuevas"].append(n)

    for k, p in par.items():
        n = destino[k]
        if n in info and not info[n]["vis"]:
            rep["pestanas_reabiertas"].append(n)
        h = rellena(libro, n, libro.ruta[n], p.lineas, mes_txt, rep, p.partida if n in rep["pestanas_nuevas"] else None)
        rotulos[n] = (libro.texto(h.celda("A7", False)) or p.rotulo).strip()
        pt = pivote(libro, libro.ruta[n])
        if not pt:                                  # se la quitaron al salir de IMPRIMIR: se le da una
            dinamica_propia(libro, modelo, n, libro.ruta[n])
            pt = pivote(libro, libro.ruta[n])
            libro.hojas()
            rep.setdefault("dinamicas_repuestas", []).append(n)
        pc = cache_de(libro, pt)
        if origen(libro, pc) != n:
            para(f"la tabla dinámica de {n} no lee de su propia pestaña, sino de {origen(libro, pc)}.")
        libro.xml(pc).set("refreshOnLoad", "1")
        (c1, f1), (c2, f2) = (ref(x) for x in libro.xml(pt, False).find(T("location")).get("ref").split(":"))
        for r in range(f1 + 1, f2 + 1):
            for j in range(ncol(c1) + 1, ncol(c2) + 1):
                if h.celda(f"{lcol(j)}{r}", False) is not None:
                    h.pon(f"{lcol(j)}{r}", None)

    activas = set(destino.values())
    for n in ("IMPRIMIR", "RESUMEN"):
        rep[n] = {}
        resumen(libro, n, activas, rotulos, rep[n])

    # la plantilla «Mi base» también lleva la fórmula de k corregida, para las pestañas que se creen a mano
    if "Mi base" in libro.ruta:
        for f in libro.xml(libro.ruta["Mi base"]).iter(T("f")):
            m = re.match(r'IF\(OR\(K(\d+)="Ruesma postventa"', f.text or "")
            if m:
                f.text = FORM["N"].format(r=m[1])

    fijas = {"Mi base", "IMPRIMIR", "RESUMEN", "ORIGEN"}
    ocultas = []
    for n, e, ruta in libro.sh:
        if ES_PV.fullmatch(n):
            if n in activas:
                e.attrib.pop("state", None)
            elif e.get("state", "visible") == "visible":
                e.set("state", "hidden")
                ocultas.append(n)
        elif n in fijas:
            e.attrib.pop("state", None)
    rep["pestanas_ocultadas"] = ocultas
    # obras sin incurrido en el mes: ocultas y sin datos (criterio de Control de Costes, 21/12/2026)
    rep["ocultas_vaciadas"] = 0
    for n, e, ruta in list(libro.sh):
        if n in activas or not es_de_obra(n) or e.get("state", "visible") == "visible":
            continue
        q = Hoja(libro, ruta)
        if libro.texto(q.celda("B6", False)) != "Fecha" or (libro.texto(q.celda("K6", False)) or "").upper() != "REPERCUSION":
            rep["avisos"].append(f"{n} está oculta y no tiene la cabecera de siempre: no la he vaciado.")
            continue
        vacia_oculta(libro, n, ruta, rellena, origen, cache_de, ref, ncol, mes_txt)
        rep["ocultas_vaciadas"] += 1
    rep["totales"] = pon_totales(libro, a.parcial, Libro)
    act = [n for n, _, _ in libro.sh].index("IMPRIMIR")
    libro.wb.find(f".//{T('workbookView')}").set("activeTab", str(act))
    libro.wb.find(f".//{T('workbookView')}").attrib.pop("firstSheet", None)
    for i, (n, e, ruta) in enumerate(libro.sh):
        sv = libro.xml(ruta, False).find(f".//{T('sheetView')}")
        if sv is not None and (sv.get("tabSelected") == "1") != (i == act):
            libro.tocados.add(ruta)
            if i == act:
                sv.set("tabSelected", "1")
            else:
                sv.attrib.pop("tabSelected")
    cp = libro.wb.find(T("calcPr"))
    cp.set("fullCalcOnLoad", "1")
    libro.guarda(a.salida)

    # control: lo escrito tiene que ser el parcial, en total y obra por obra
    tot = {destino[k]: r2(p.detalle) for k, p in par.items()}
    sal = dict(archivo=a.salida, mes=a.mes, obras=len(par), lineas=sum(len(p.lineas) for p in par.values()),
               importe=r2(sum(tot.values())), por_pestana=tot, **rep)
    escribe_json(a.informe, sal)
    print(json.dumps({q: v for q, v in sal.items() if q != "por_pestana"}, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
