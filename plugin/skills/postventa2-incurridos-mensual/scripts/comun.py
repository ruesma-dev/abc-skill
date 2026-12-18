"""Piezas comunes de la skill de incurridos de Postventa (POSTV2)."""
import copy
import datetime as dt
import json
import re
import sys

import openpyxl
from openpyxl.styles import PatternFill

MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
         "septiembre", "octubre", "noviembre", "diciembre"]
CUADRO = "TOTAL INCURRIDO OBRAS"
CONTROL = "CONTROL"
NUEVO, SUSTITUYE, MODIFICADO, AJUSTE = (
    "NUEVO", "FACTURA (sustituye albarán)", "MODIFICADO", "AJUSTE")
COLOR = {NUEVO: "FFC6EFCE", SUSTITUYE: "FFFCE4D6", MODIFICADO: "FFFFF2CC", AJUSTE: "FFDDEBF7"}


def para(msg):
    sys.exit("PARADA: " + msg)


def leer(path):
    """Salida de `consultar` (columnas/filas, con o sin envoltorio) -> lista de dicts."""
    d = json.load(open(path, encoding="utf-8"))
    if isinstance(d, dict) and isinstance(d.get("result"), str):
        d = json.loads(d["result"])
    if isinstance(d, list):
        return d
    if d.get("truncado"):
        para(f"la consulta {path} llegó recortada. Pártela en tramos más pequeños y repítela.")
    return [dict(zip(d["columnas"], f)) for f in d["filas"]]


def r2(x):
    return round(float(x or 0) + 0.0, 2)


def nk(cod):
    """Clave común de una obra: 0654-B, 654B -> 654B; 0677, 677, 677.0 -> 677."""
    s = re.sub(r"[\s_-]", "", str(cod)).upper()
    s = re.sub(r"\.0$", "", s)
    return s.lstrip("0")


def valor(v):
    """Número de una celda: constante o fórmula que solo tenga números (=a+b*0.5)."""
    if v is None or v == "":
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().lstrip("=").replace(" ", "")
    if re.fullmatch(r"[-+*/().\d]+", s):
        return float(eval(s, {"__builtins__": {}}))  # solo dígitos y operadores
    raise ValueError(f"no es un número: {v!r}")


class Numeros:
    """Lee números de celdas. Si la fórmula tiene referencias, usa el valor que guardó Excel."""

    def __init__(self, path):
        self.path, self.wb, self.avisos = path, None, []

    def __call__(self, cel):
        try:
            return valor(cel.value)
        except ValueError:
            pass
        if self.wb is None:
            self.wb = openpyxl.load_workbook(self.path, data_only=True)
        v = self.wb[cel.parent.title][cel.coordinate].value if cel.parent.title in self.wb.sheetnames else None
        if not isinstance(v, (int, float)):
            para(f"no puedo leer {cel.parent.title}!{cel.coordinate} ({cel.value}). Ábrelo y guárdalo en Excel, o pon el número.")
        t = f"{cel.parent.title}!{cel.coordinate} lleva una fórmula con referencias ({cel.value}); uso su valor, {v:.2f} €."
        if t not in self.avisos:
            self.avisos.append(t)
        return float(v)


def fecha(s):
    if isinstance(s, dt.datetime):
        return s
    if isinstance(s, dt.date):
        return dt.datetime(s.year, s.month, s.day)
    return dt.datetime.strptime(str(s)[:10], "%Y-%m-%d")


def dmy(d):
    return fecha(d).strftime("%d/%m/%Y")


def tipo(x):
    """TIPO de una línea nueva (regla de Control de Costes)."""
    if x["origen"] == "PARTE":
        th = (x.get("tipo_hora") or "").upper()
        if x.get("unidad") == "HORA":
            return "CD_PP"
        if "VEHICULO" in th or "KILOMETRO" in th:
            return "IND_VE"
        return "IND_CO" if x.get("unidad") == "UD" else "IND_MO"
    return "IND_VE" if "AYVENS" in (x.get("entidad") or "").upper() else "CD"


def estilo(dst, src):
    if src is not None and src.has_style:
        dst._style = copy.copy(src._style)


def pinta(celdas, estado):
    for c in celdas:
        c.fill = PatternFill("solid", fgColor=COLOR[estado]) if estado in COLOR else PatternFill()


def obra_celda(k):
    return int(k) if k.isdigit() else k


class Pestana:
    """Lee una pestaña xxxxPV: cabecera, detalle, pie y notas manuales."""

    def __init__(self, ws, num=None):
        self.ws = ws
        num = num or (lambda cel: valor(cel.value))
        self.cab = next((r for r in range(1, 15) if ws.cell(r, 2).value == "Fecha"), None)
        if not self.cab:
            para(f"la pestaña {ws.title} no tiene la cabecera «Fecha» en la columna B.")
        self.rot = self.cab + 1
        self.rotulo = str(ws.cell(self.rot, 1).value or "")
        self.partida = self.rotulo.split("·")[0].strip()
        self.k = nk(self.partida)
        self.ini = self.rot + 1
        self.hasta = self.total = None
        for r in range(self.ini, ws.max_row + 1):
            a = str(ws.cell(r, 1).value or "").upper()
            if "INCURRIDO A ORIGEN HASTA" in a:
                self.hasta = r
            elif "TOTAL P" in a:            # TOTAL POSTV2 / TOTAL PARCIAL
                self.total = r
                break
        if not self.total:
            para(f"la pestaña {ws.title} no tiene la fila de TOTAL.")
        fin = self.hasta or self.total
        self.lineas = []
        for r in range(self.ini, fin):
            v = [ws.cell(r, c).value for c in range(2, 13)]
            if v[1] in (None, "") and v[6] in (None, ""):
                continue
            self.lineas.append(dict(
                fila=r, fecha=v[0], codigo=str(v[1] or "").strip(), entidad=v[2], desc=v[3] or "",
                cantidad=v[4], precio=v[5], importe=r2(num(ws.cell(r, 8))), tipo=v[7], obra=v[8],
                estado=v[9] or "", obs=v[10] or ""))
        self.hasta_v = ws.cell(self.hasta, 8).value if self.hasta else 0
        if self.hasta:
            n = num(ws.cell(self.hasta, 8))
            try:
                valor(self.hasta_v)
            except ValueError:
                self.hasta_v = r2(n)
        self.detalle = r2(sum(x["importe"] for x in self.lineas))
        self.total_v = r2(self.detalle + valor(self.hasta_v))


def pestanas(wb, num=None):
    out = {}
    for ws in wb.worksheets:
        if re.fullmatch(r"\d+\w*-?PV", ws.title):
            p = Pestana(ws, num)
            if p.k in out:
                para(f"hay dos pestañas para la obra {p.k}: {out[p.k].ws.title} y {ws.title}.")
            out[p.k] = p
    if not out:
        para("el archivo no tiene pestañas xxxxPV.")
    return out


def filas_cuadro(ws):
    """Devuelve ({clave: fila}, fila de totales) de TOTAL INCURRIDO OBRAS."""
    f, tot = {}, None
    for r in range(5, ws.max_row + 1):
        if "TOTAL" in str(ws.cell(r, 2).value or "").upper() and ws.cell(r, 1).value is None:
            tot = r
            break
        if ws.cell(r, 1).value is not None:
            f[nk(ws.cell(r, 1).value)] = r
    if not tot:
        para("no encuentro la fila de totales en TOTAL INCURRIDO OBRAS.")
    return f, tot


def rehaz_total(wb, filas):
    """Reescribe TOTAL (detalle plano) y ajusta Tabla13 a todas las filas."""
    ws = wb["TOTAL"]
    mod = [copy.copy(ws.cell(2, c)._style) for c in range(1, 11)]
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row)
    for i, x in enumerate(filas, start=2):
        v = [x["fecha"], x["codigo"], x["entidad"], x["desc"], x["cantidad"], x["precio"],
             x["importe"], x["tipo"], x["obra"], x["estado"] or None]
        for c, val in enumerate(v, start=1):
            cel = ws.cell(i, c, val)
            cel._style = copy.copy(mod[c - 1])
        ws.cell(i, 1).number_format = "dd/mm/yyyy"
        pinta([ws.cell(i, 10)], x["estado"])
    for t in ws.tables.values():
        t.ref = f"A1:I{len(filas) + 1}"
        if t.autoFilter:
            t.autoFilter.ref = t.ref


def refresca(wb):
    for ws in wb.worksheets:
        for p in getattr(ws, "_pivots", []):
            p.cache.refreshOnLoad = True
    wb.calculation.fullCalcOnLoad = True


def escribe_json(path, d):
    json.dump(d, open(path, "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=str)
