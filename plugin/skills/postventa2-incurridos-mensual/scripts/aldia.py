"""Deja un detalle o un parcial como lo guardaría Excel: tablas dinámicas al día y fórmulas con su resultado.

openpyxl guarda las fórmulas sin resultado y las tablas dinámicas con los datos del mes anterior, y además enlaza todas
las cachés con los registros de la primera. En Vista protegida (o en un visor) se veían vacías o antiguas.

  guarda_al_dia(wb, path)   en lugar de wb.save(path)
"""
import copy
import datetime as dt
import posixpath
import re
import zipfile

from lxml import etree
from openpyxl.utils import get_column_letter as L, range_boundaries

from comun import para, r2, refresca

S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RI = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
T = lambda t: f"{{{S}}}{t}"  # noqa: E731
INDIRECTOS, RESUMEN = "INDIRECTOS", "TABLA RESUMEN OBRAS"
IND = ("IND_CO", "IND_MO", "IND_VE")
TIPOS = ("CD", "IND_CO", "IND_MO", "IND_VE", "CD_PP")
GRAL = "Total general"
CAMPOS = ("Fecha", "Código", "Entidad", "Descripción", "Cantidad", "Precio", "Importe", "TIPO", "OBRA")


def clave(v):
    return None if v is None else v if isinstance(v, (int, float)) else str(v).casefold()


def orden_obra(o):
    return (isinstance(o, str), o)


# ------------------------------------------------------------------ celdas de las dinámicas

def _estilos(ws, f, c):
    return copy.copy(ws.cell(f, c)._style)


def _escribe(ws, ref, filas, cols, valor, rot_f, rot_c):
    """Vuelve a escribir la tabla dinámica: 2 filas de cabecera, datos y total general."""
    c1, f1, c2, f2 = range_boundaries(ref)
    est = {(i, j): _estilos(ws, f, c) for i, f in (("t", f1), ("c", f1 + 1), ("d", f1 + 2), ("g", f2))
           for j, c in ((0, c1), (1, c1 + 1), (2, c2))}
    limpio = _estilos(ws, 1, 1)
    n2, m2 = c1 + len(cols) + 1, f1 + len(filas) + 2
    for f in range(f1, max(f2, m2) + 1):
        for c in range(c1, max(c2, n2) + 1):
            cel = ws.cell(f, c)
            cel.value, cel._style = None, copy.copy(limpio)
    for f in range(f1, m2 + 1):
        for c in range(c1, n2 + 1):
            i = "t" if f == f1 else "c" if f == f1 + 1 else "g" if f == m2 else "d"
            cel = ws.cell(f, c)
            cel._style = copy.copy(est[i, 0 if c == c1 else 2 if c == n2 else 1])
            o = None if i in "tc" else GRAL if f == m2 else filas[f - f1 - 2]
            q = None if c == c1 else GRAL if c == n2 else cols[c - c1 - 1]
            if i == "t":
                cel.value = "Suma de Importe" if c == c1 else rot_c if c == c1 + 1 else None
            elif i == "c":
                cel.value = rot_f if c == c1 else q
            else:
                cel.value = o if c == c1 else valor(None if o == GRAL else o, None if q == GRAL else q)
    return f"{L(c1)}{f1}:{L(n2)}{m2}"


def _dinamicas(wb):
    """Recalcula las dos dinámicas desde TOTAL. Devuelve lo que hay que escribir después en su XML."""
    filas = [tuple(r) for r in wb["TOTAL"].iter_rows(min_row=2, max_col=9, values_only=True) if r[8] is not None]
    suma = {}
    for r in filas:
        suma[r[8], r[7]] = suma.get((r[8], r[7]), 0.0) + float(r[6] or 0)
    tipos = [t for t in TIPOS if any(q[1] == t for q in suma)] + sorted({str(q[1]) for q in suma} - set(TIPOS))
    raros = [t for t in tipos if t not in TIPOS]
    if raros:
        para(f"hay líneas con un TIPO que no conozco: {', '.join(raros)}. Corrígelo en la pestaña y en TOTAL.")

    def total(o, ts):
        v = [x for (a, b), x in suma.items() if (o is None or a == o) and b in ts]
        return r2(sum(v)) if v else None

    plan = {}
    for ws in wb.worksheets:
        n = ws.title.strip()
        if n not in (INDIRECTOS, RESUMEN) or not getattr(ws, "_pivots", None):
            continue
        p = ws._pivots[0]
        if n == RESUMEN:
            obras = sorted({q[0] for q in suma}, key=orden_obra)
            p.location.ref = _escribe(ws, p.location.ref, obras, tipos, lambda o, t: total(o, [t] if t else TIPOS), "OBRA", "TIPO DE COSTE")
            plan[ws.title] = dict(filas=obras, cols=tipos, vistos=set(TIPOS), datos=filas)
        else:
            obras = sorted({q[0] for q in suma if q[1] in IND}, key=orden_obra)
            ti = [t for t in tipos if t in IND]
            p.location.ref = _escribe(ws, p.location.ref, ti, obras, lambda t, o: total(o, [t] if t else IND), "TIPO DE COSTE", "OBRA")
            for c in range(2, len(obras) + 3):
                d = ws.column_dimensions[L(c)]
                d.width, d.hidden = max(d.width or 0, 11.5), False
            plan[ws.title] = dict(filas=ti, cols=obras, vistos=set(IND), datos=filas)
    return plan


# ------------------------------------------------------------------ XML de las dinámicas

def _compartidos(vals, lista):
    """<sharedItems> con los atributos que pone Excel. lista: se guardan los valores (campo de fila o columna)."""
    e = etree.Element(T("sharedItems"))
    hay = [v for v in vals if v is not None]
    vacio = len(hay) < len(vals)
    fe = [v for v in hay if isinstance(v, dt.datetime)]
    nu = [v for v in hay if isinstance(v, (int, float))]
    tx = [v for v in hay if isinstance(v, str)]
    if fe and not nu and not tx:
        if not vacio:
            e.set("containsSemiMixedTypes", "0")
        for k, v in (("containsNonDate", "0"), ("containsDate", "1"), ("containsString", "0"), ("minDate", f"{min(fe):%Y-%m-%dT00:00:00}"),
                     ("maxDate", f"{max(fe) + dt.timedelta(days=1):%Y-%m-%dT00:00:00}")):
            e.set(k, v)
    elif nu:
        if tx:
            e.set("containsMixedTypes", "1")
        else:
            if not vacio:
                e.set("containsSemiMixedTypes", "0")
            e.set("containsString", "0")
        e.set("containsNumber", "1")
        if all(float(v).is_integer() for v in nu):
            e.set("containsInteger", "1")
        e.set("minValue", repr(min(nu)))
        e.set("maxValue", repr(max(nu)))
    if vacio:
        e.set("containsBlank", "1")
    if any(len(v) > 255 for v in tx):
        e.set("longText", "1")
    ind = {}
    if lista:
        for v in vals:
            if clave(v) not in ind:
                ind[clave(v)] = len(ind)
                e.append(_dato(v))
        e.set("count", str(len(ind)))
    return e, ind


def _dato(v):
    if v is None:
        return etree.Element(T("m"))
    if isinstance(v, dt.datetime):
        return etree.Element(T("d"), v=f"{v:%Y-%m-%dT%H:%M:%S}")
    if isinstance(v, (int, float)):
        return etree.Element(T("n"), v=repr(v))
    return etree.Element(T("s"), v=v)


def _rehaz_xml(pt, pc, plan):
    """Escribe caché, registros y elementos de una dinámica para que digan lo mismo que TOTAL."""
    campos = [f.get("name") for f in pc.find(T("cacheFields"))]
    if any(c not in CAMPOS for c in campos):
        para(f"la tabla dinámica tiene un campo que no conozco: {campos}.")
    datos = [[r[CAMPOS.index(c)] for c in campos] for r in plan["datos"]]
    if pc.find(f".//{T('worksheetSource')}").get("ref"):       # lee columnas enteras: Excel cuenta una fila vacía
        datos.append([None] * len(campos))
    pf = pt.find(T("pivotFields"))
    ejes = [i for i, f in enumerate(pf) if f.get("axis")]
    ind = {}
    for i, f in enumerate(pc.find(T("cacheFields"))):
        for e in list(f):
            f.remove(e)
        vals = [d[i] for d in datos]
        e, ind[i] = _compartidos(vals, i in ejes)
        f.append(e)
    reg = etree.Element(T("pivotCacheRecords"), nsmap={None: S}, count=str(len(datos)))
    for d in datos:
        r = etree.SubElement(reg, T("r"))
        for i, v in enumerate(d):
            r.append(etree.Element(T("x"), v=str(ind[i][clave(v)])) if i in ejes else _dato(v))
    pc.set("recordCount", str(len(datos)))
    pc.set("refreshOnLoad", "1")
    # elementos de los campos de fila y columna, en su orden
    pos = {}
    for i in ejes:
        c = campos[i]
        f = pf[i]
        for e in list(f):
            if e.tag == T("items"):
                f.remove(e)
        vals = list({clave(d[i]): d[i] for d in datos}.values())
        if c == "TIPO":
            vals.sort(key=lambda v: (v is None, TIPOS.index(v) if v in TIPOS else 99))
        elif c == "OBRA":
            vals.sort(key=lambda v: (v is None, isinstance(v, str), v if v is not None else 0))
        else:
            vals.sort(key=lambda v: (v is None, isinstance(v, str), clave(v) if v is not None else 0))
        it = etree.Element(T("items"))
        f.insert(0, it)
        pos[c] = {}
        plegar = i == int(pt.find(T("rowFields"))[0].get("x")) or c == "Entidad"
        for j, v in enumerate(vals):
            e = etree.SubElement(it, T("item"), x=str(ind[i][clave(v)]))
            if plegar:
                e.set("sd", "0")
            if c == "TIPO" and v not in plan["vistos"]:
                e.set("h", "1")
            pos[c][clave(v)] = j
        etree.SubElement(it, T("item"), t="default")
        it.set("count", str(len(it)))
    for tag, campo, vs in (("rowItems", int(pt.find(T("rowFields"))[0].get("x")), plan["filas"]),
                           ("colItems", int(pt.find(T("colFields"))[0].get("x")), plan["cols"])):
        g = pt.find(T(tag))
        for e in list(g):
            g.remove(e)
        for v in vs:
            etree.SubElement(etree.SubElement(g, T("i")), T("x"), v=str(pos[campos[campo]][clave(v)]))
        etree.SubElement(etree.SubElement(g, T("i"), t="grand"), T("x"))
        g.set("count", str(len(g)))
    for e in pt.findall(T("formats")):         # formatos atados a la posición de una obra concreta
        pt.remove(e)
    return reg


# ------------------------------------------------------------------ resultado de las fórmulas

class Calcula:
    """Las fórmulas de estos libros: sumas, restas, SUM, referencias a otras hojas y el total de una dinámica."""

    def __init__(self, wb):
        self.wb, self.memo, self.falla = wb, {}, []

    def celda(self, hoja, a):
        k = (hoja, a)
        if k in self.memo:
            return self.memo[k]
        self.memo[k] = 0.0                      # corta referencias circulares
        v = self.wb[hoja][a].value
        if isinstance(v, str) and v.startswith("="):
            v = self.formula(hoja, v)
        self.memo[k] = v
        return v

    def num(self, hoja, a):
        v = self.celda(hoja, a)
        return float(v) if isinstance(v, (int, float)) else 0.0

    def formula(self, hoja, f):
        s = f[1:]

        def suma(m):
            h = (m[1] or m[2] or hoja).replace("''", "'")
            c1, f1, c2, f2 = range_boundaries(m[3].replace("$", ""))
            mx = self.wb[h].max_row
            return repr(sum(self.num(h, f"{L(c)}{r}") for r in range(f1, min(f2, mx) + 1) for c in range(c1, c2 + 1)))

        def dinamica(m):
            p = self.wb[hoja]._pivots[0].location.ref.split(":")[1]
            return repr(self.num(hoja, p))
        s = re.sub(r"GETPIVOTDATA\(\"Importe\",\$?[A-Z]+\$?\d+\)", dinamica, s)
        s = re.sub(r"SUM\((?:'((?:[^']|'')+)'!|(\w+)!)?(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)\)", suma, s)
        s = re.sub(r"(?:'((?:[^']|'')+)'!|\b(\w+)!)(\$?[A-Z]{1,3}\$?\d+)",
                   lambda m: f"({self.num((m[1] or m[2]).replace(chr(39) * 2, chr(39)), m[3].replace('$', ''))!r})", s)
        s = re.sub(r"(?<![\w.])\$?([A-Z]{1,3})\$?(\d+)(?![\w(])", lambda m: f"({self.num(hoja, m[1] + m[2])!r})", s)
        if not re.fullmatch(r"[-+*/().\d\se]+", s):
            self.falla.append(f"{hoja}: {f}")
            return None
        try:
            return float(eval(s, {"__builtins__": {}}))   # solo dígitos y operadores
        except (SyntaxError, ZeroDivisionError):
            self.falla.append(f"{hoja}: {f}")
            return None


# ------------------------------------------------------------------ guardar

def guarda_al_dia(wb, path):
    plan = _dinamicas(wb)
    refresca(wb)
    wb.save(path)
    z = zipfile.ZipFile(path)
    b = {i.filename: z.read(i) for i in z.infolist()}
    z.close()

    def rels(p):
        q = posixpath.join(posixpath.dirname(p), "_rels", posixpath.basename(p) + ".rels")
        return {e.get("Id"): (e.get("Type").rsplit("/", 1)[1], posixpath.normpath(posixpath.join(
            "/" + posixpath.dirname(p), e.get("Target"))).lstrip("/")) for e in etree.fromstring(b[q])} if q in b else {}

    def xml(e):
        return etree.tostring(e, xml_declaration=True, encoding="UTF-8", standalone=True)
    lib = rels("xl/workbook.xml")
    cal = Calcula(wb)
    for s in etree.fromstring(b["xl/workbook.xml"]).iter(T("sheet")):
        n, ruta = s.get("name"), lib[s.get(RI)][1]
        if n in plan:
            pt = next(q for t, q in rels(ruta).values() if t == "pivotTable")
            pc = next(q for t, q in rels(pt).values() if t == "pivotCacheDefinition")
            pr = pc.replace("Definition", "Records")
            x, d = etree.fromstring(b[pt]), etree.fromstring(b[pc])
            b[pr] = xml(_rehaz_xml(x, d, plan[n]))
            b[pt], b[pc] = xml(x), xml(d)
            # cada caché, con sus propios registros
            q = posixpath.join(posixpath.dirname(pc), "_rels", posixpath.basename(pc) + ".rels")
            r = etree.fromstring(b[q])
            for e in r:
                if e.get("Type").endswith("/pivotCacheRecords"):
                    e.set("Target", "/" + pr)
            b[q] = xml(r)
        if b"<f>" not in b[ruta] and b"<f " not in b[ruta]:
            continue
        x = etree.fromstring(b[ruta])
        for c in x.iter(T("c")):
            if c.find(T("f")) is None:
                continue
            v = cal.celda(n, c.get("r"))
            for e in c.findall(T("v")):
                c.remove(e)
            c.attrib.pop("t", None)
            if isinstance(v, (int, float)):
                etree.SubElement(c, T("v")).text = repr(round(v, 8) + 0.0)
        b[ruta] = xml(x)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as o:
        for k, v in b.items():
            o.writestr(k, v)
    return [f"No he podido calcular {q}: se verá al habilitar la edición en Excel." for q in cal.falla]
