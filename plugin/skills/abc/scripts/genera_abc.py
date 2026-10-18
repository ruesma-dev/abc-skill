"""Genera el Formato ABC de una obra, con la identidad de Construcciones Ruesma.

Uso:
  python genera_abc.py --cd cd.json --ci ci.json --config config.json --salida "<obra>_FORMATO ABC.xlsx"

--cd y --ci aceptan tal cual la salida de la herramienta `consultar` del conector
bbdd-ruesma-azure (el JSON con "columnas" y "filas", o el fichero en que la
guarda el cliente cuando es grande, con la forma {"result": "<json>"}), o una
lista de objetos.

config.json:
  {
    "codigo_obra": "9999",
    "nombre_obra": "OBRA DE EJEMPLO (DATOS INVENTADOS)",
    "version_master": 1,
    "fecha_datos": "01/01/2026",
    "capitulos_instalaciones": {"08": "INSTALACIÓN DE FONTANERÍA", ...},
    "venta": 1000000.00,
    "proporcionales": 100000.00,
    "umbral": 0.9                       (opcional)
  }
"""
import argparse
import json
import sys

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties


def leer_filas(path):
    """Lee la salida de `consultar` (o una lista de dicts) y devuelve lista de dicts."""
    data = json.load(open(path, encoding="utf-8"))
    if isinstance(data, dict) and "result" in data and isinstance(data["result"], str):
        data = json.loads(data["result"])
    if isinstance(data, dict) and "columnas" in data:
        if data.get("truncado"):
            sys.exit(f"ERROR: la consulta de {path} llegó TRUNCADA; repítela con más límite.")
        return [dict(zip(data["columnas"], f)) for f in data["filas"]]
    if isinstance(data, list):
        return data
    sys.exit(f"ERROR: formato no reconocido en {path}")


def arbol_ci(filas):
    """Ordena el coste indirecto como en Sigrid (recorrido del árbol por partida_id).

    Deja fuera la raíz, las líneas sin fila en la versión del master y los
    capítulos de primer nivel cuyo importe total es cero (p. ej. CI.7)."""
    por_id = {f["partida_id"]: f for f in filas}
    hijos = {}
    for f in filas:
        hijos.setdefault(f["capitulo_padre_id"], []).append(f)
    for v in hijos.values():
        v.sort(key=lambda x: x["partida_id"])

    def total(f):
        if not f["es_capitulo"]:
            return f["importe"] or 0
        return sum(total(h) for h in hijos.get(f["partida_id"], []))

    salida = []

    def visita(f):
        if f["es_capitulo"]:
            if f["nivel"] >= 1:
                salida.append([f["codigo_partida"], f["descripcion_corta"], None, None, None, None, 1])
            for h in hijos.get(f["partida_id"], []):
                if f["nivel"] == 0 and h["es_capitulo"] and total(h) == 0:
                    continue  # capítulo de primer nivel entero a cero
                visita(h)
        elif f["importe"] is not None:
            salida.append([f["codigo_partida"], f["descripcion_corta"], f["unidad_medida"],
                           f["cantidad"], f["precio"], f["importe"], 0])

    raices = [f for f in filas if f["capitulo_padre_id"] not in por_id]
    for r in sorted(raices, key=lambda x: x["partida_id"]):
        visita(r)
    return salida


ap = argparse.ArgumentParser()
ap.add_argument("--cd", required=True)
ap.add_argument("--ci", required=True)
ap.add_argument("--config", required=True)
ap.add_argument("--salida", required=True)
args = ap.parse_args()

partidas = leer_filas(args.cd)
for p in partidas:
    p["categoria"] = "CD"
ci_rows = arbol_ci(leer_filas(args.ci))
cfg = json.load(open(args.config, encoding="utf-8"))
out_path = args.salida

TITULO = f'{cfg["codigo_obra"]}_{cfg["nombre_obra"]}'
INST_CAPS = cfg["capitulos_instalaciones"]
UMBRAL = cfg.get("umbral", 0.9)
FUENTE = (f'Sigrid vía datamart (datos de {cfg["fecha_datos"]}), obra {cfg["codigo_obra"]}, '
          f'master de coste y de venta versión {cfg["version_master"]}')
SUBTITULO = (f'Presupuesto de coste de oficina técnica (master v{cfg["version_master"]}) · '
             f'datos de {cfg["fecha_datos"]}')

# ---------------- Identidad Ruesma ----------------
ROJO = "AD1833"        # rojo corporativo (firmas de correo del grupo)
ROJO_OSC = "7E1125"
ROJO_TINTE = "F6DDE2"  # cabeceras de segundo nivel
ROJO_SUAVE = "FBF0F2"  # filas de capítulo
GRIS_TXT = "3A3A3A"
GRIS_MED = "7F7F7F"
GRIS_LINEA = "D9D9D9"
GRIS_TOTAL = "EDEDED"
CREMA = "FFF6DB"       # celdas a rellenar por el jefe de obra
FUENTE_TXT = "Arial"

f_norm = Font(name=FUENTE_TXT, size=9, color=GRIS_TXT)
f_bold = Font(name=FUENTE_TXT, size=9, bold=True, color=GRIS_TXT)
f_cap = Font(name=FUENTE_TXT, size=9, bold=True, color=ROJO_OSC)
f_input = Font(name=FUENTE_TXT, size=9, color="1F3B8C")   # dato de Sigrid
f_link = Font(name=FUENTE_TXT, size=9, color="1E6B3A")    # enlace a otra pestaña
f_band = Font(name=FUENTE_TXT, size=11, bold=True, color="FFFFFF")
f_band_r = Font(name=FUENTE_TXT, size=9, color="FFFFFF")
f_titulo = Font(name=FUENTE_TXT, size=14, bold=True, color=ROJO)
f_obra = Font(name=FUENTE_TXT, size=10, bold=True, color=GRIS_TXT)
f_sub = Font(name=FUENTE_TXT, size=8, italic=True, color=GRIS_MED)
f_head = Font(name=FUENTE_TXT, size=9, bold=True, color="FFFFFF")
f_head2 = Font(name=FUENTE_TXT, size=8, bold=True, color=ROJO_OSC)
f_nota = Font(name=FUENTE_TXT, size=8, italic=True, color=GRIS_MED)

fill_band = PatternFill("solid", fgColor=ROJO)
fill_head = PatternFill("solid", fgColor=ROJO)
fill_head_jo = PatternFill("solid", fgColor=ROJO_OSC)
fill_head2 = PatternFill("solid", fgColor=ROJO_TINTE)
fill_cap = PatternFill("solid", fgColor=ROJO_SUAVE)
fill_jo = PatternFill("solid", fgColor=CREMA)
fill_tot = PatternFill("solid", fgColor=GRIS_TOTAL)
NOFILL = PatternFill()

linea = Side(style="thin", color=GRIS_LINEA)
blanca = Side(style="thin", color="FFFFFF")
roja = Side(style="medium", color=ROJO)
b_cell = Border(bottom=linea)
b_head = Border(left=blanca, right=blanca, top=blanca, bottom=blanca)
b_tot = Border(top=roja, bottom=linea)

NUM = '#,##0.00;-#,##0.00;"-"'
NUM_DESV = '#,##0.00;[Red]-#,##0.00;"-"'
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center")
LEFT_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)

HEAD_ROW1, HEAD_ROW2, DS = 6, 7, 8   # filas de cabecera y primera fila de datos


def cap_cd(p):
    """Capítulo de primer nivel de la partida (bajo la raíz CD si la hay)."""
    segs = p["ruta_capitulos"].split(" > ")
    if len(segs) > 1 and segs[0].upper().startswith("CD"):
        return segs[1]
    return segs[0]


# ---------------- Datos ----------------
cd = [p for p in partidas if p["categoria"] == "CD"]
total_cd_inst = round(sum(p["importe"] for p in cd), 2)
inst = [p for p in cd if cap_cd(p) in INST_CAPS]
resto = sorted([p for p in cd if cap_cd(p) not in INST_CAPS], key=lambda p: -p["importe"])
# Detalle de la pestaña de instalaciones: por capítulo, o por subcapítulo en los
# capítulos listados en "instalaciones_por_subcapitulo" (caso de un único capítulo
# de instalaciones con subcapítulos, como la 0705).
POR_SUB = set(cfg.get("instalaciones_por_subcapitulo", []))
DESC_SUB = cfg.get("descripciones_subcapitulos", {})


def grupo_inst(p):
    cap = cap_cd(p)
    if cap in POR_SUB:
        segs = p["ruta_capitulos"].split(" > ")
        i = segs.index(cap)
        return segs[i + 1] if i + 2 < len(segs) else cap
    return cap


inst_por_cap = {}
for p in inst:
    inst_por_cap[grupo_inst(p)] = inst_por_cap.get(grupo_inst(p), 0) + p["importe"]
pa = round(sum(inst_por_cap.values()), 2)
caps_con_partidas = {cap_cd(p) for p in inst}


def clave_natural(c):
    return [int(t) if t.isdigit() else t for t in c.replace("-", ".").split(".")]

acc, sel = pa, []
for p in resto:  # se incluye la partida que cruza el umbral
    if acc >= UMBRAL * total_cd_inst:
        break
    sel.append(p)
    acc += p["importe"]

wb = Workbook()


# ---------------- Utilidades de maquetación ----------------
def banda(ws, ncols, titulo_hoja):
    """Banda corporativa, título de la pestaña y datos de la obra (filas 1-4)."""
    last = get_column_letter(ncols)
    for col in range(1, ncols + 1):
        ws.cell(1, col).fill = fill_band
    ws["A1"] = "CONSTRUCCIONES RUESMA, S.A."
    ws["A1"].font = f_band
    ws["A1"].alignment = LEFT
    c = ws.cell(1, ncols, "Departamento de Control de Costes")
    c.font, c.alignment = f_band_r, Alignment(horizontal="right", vertical="center")
    ws.row_dimensions[1].height = 24
    ws["A2"] = titulo_hoja
    ws["A2"].font = f_titulo
    ws.row_dimensions[2].height = 22
    ws["A3"] = TITULO
    ws["A3"].font = f_obra
    ws["A4"] = SUBTITULO
    ws["A4"].font = f_sub
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = ROJO
    # impresión
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.6
    ws.oddFooter.left.text = "Construcciones Ruesma, S.A. · Formato ABC"
    ws.oddFooter.left.size = 8
    ws.oddFooter.right.text = "Página &P de &N"
    ws.oddFooter.right.size = 8
    return last


# Columnas «% partida» y «% acumulado» (solo REVISIÓN CD, desde la 1.1.0): van tras
# el importe de origen y desplazan dos posiciones todo lo que queda a su derecha.
PCT = ["% partida", "% acumulado"]


def cabecera_revision(ws, titulo_hoja, bloque1, obs_cols, porcentajes=False):
    x = len(PCT) if porcentajes else 0  # desplazamiento de J.O., desviación y estado
    ncols = 13 + x + len(obs_cols)
    banda(ws, ncols, titulo_hoja)
    h1 = (["Código", "Capítulo / partida", "U.M.", bloque1, None, None] + [None] * x +
          ["REVISIÓN COSTE J.O.", None, None, "DESVIACIÓN", None, None, "Estado"] + obs_cols)
    h2 = ([None, None, None, "Medición", "Precio", "Importe"] + PCT[:x] +
          ["Medición", "Precio", "Importe", "Medición", "Precio", "Importe"])
    for i in range(1, ncols + 1):
        c1 = ws.cell(HEAD_ROW1, i, h1[i - 1])
        c1.font, c1.alignment, c1.border = f_head, CENTER, b_head
        c1.fill = fill_head_jo if 7 + x <= i <= 9 + x or i >= 13 + x else fill_head
        c2 = ws.cell(HEAD_ROW2, i, h2[i - 1] if i <= len(h2) else None)
        c2.font, c2.alignment, c2.border, c2.fill = f_head2, CENTER, b_head, fill_head2
    for rng in ("A{0}:A{1}", "B{0}:B{1}", "C{0}:C{1}"):
        ws.merge_cells(rng.format(HEAD_ROW1, HEAD_ROW2))
    # estudio (con los % si los hay), revisión J.O. y desviación
    for ini, fin in ((4, 6 + x), (7 + x, 9 + x), (10 + x, 12 + x)):
        ws.merge_cells(start_row=HEAD_ROW1, start_column=ini, end_row=HEAD_ROW1, end_column=fin)
    for col in range(13 + x, ncols + 1):
        ws.merge_cells(start_row=HEAD_ROW1, start_column=col, end_row=HEAD_ROW2, end_column=col)
    ws.row_dimensions[HEAD_ROW1].height = 20
    ws.row_dimensions[HEAD_ROW2].height = 16
    widths = ([11, 52, 6, 12, 13, 14] + [11, 12][:x] + [12, 13, 14, 12, 14, 14, 12] +
              [28] * len(obs_cols))
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = ws.cell(DS, 4)
    ws.print_title_rows = f"{HEAD_ROW1}:{HEAD_ROW2}"
    return ncols


def fila(ws, r, cod, desc, um, med, pre, imp, ncols, capitulo=False, med_rev=None, pre_rev=None,
         porcentajes=False):
    x = len(PCT) if porcentajes else 0
    ws.cell(r, 1, cod)
    ws.cell(r, 2, desc)
    ws.cell(r, 3, um)
    for col in range(1, ncols + 1):
        c = ws.cell(r, col)
        c.border = b_cell
        c.font = f_cap if capitulo else f_norm
        c.alignment = LEFT_WRAP if col == 2 else (CENTER if col in (1, 3, 13 + x) else Alignment(vertical="center"))
        if capitulo:
            c.fill = fill_cap
    if capitulo:
        return
    for col, v in ((4, med), (5, pre), (6, imp)):
        c = ws.cell(r, col, v)
        c.font, c.number_format = f_input, NUM
    if porcentajes:  # % sobre el coste directo con instalaciones; la primera fila abre el acumulado
        ws.cell(r, 7, f"=F{r}/RESUMEN!$B$21").number_format = "0.00%"
        ws.cell(r, 8, f"=G{r}" if r == DS else f"=H{r - 1}+G{r}").number_format = "0.00%"
    med_jo, pre_jo, imp_jo = (get_column_letter(col + x) for col in (7, 8, 9))  # columnas J.O.
    g, h = ws.cell(r, 7 + x, med_rev), ws.cell(r, 8 + x, pre_rev)
    for c in (g, h):
        c.number_format = NUM
        if c.value is None:
            c.fill = fill_jo
    ws.cell(r, 9 + x, f"={med_jo}{r}*{pre_jo}{r}").number_format = NUM
    ws.cell(r, 10 + x, f"={med_jo}{r}-D{r}").number_format = NUM_DESV
    ws.cell(r, 11 + x, f"={pre_jo}{r}-E{r}").number_format = NUM_DESV
    ws.cell(r, 12 + x, f"={imp_jo}{r}-F{r}").number_format = NUM_DESV
    for col in range(13 + x, ncols + 1):
        ws.cell(r, col).fill = fill_jo


def totales(ws, r, first, last, ncols, porcentajes=False):
    x = len(PCT) if porcentajes else 0
    for col in range(1, ncols + 1):
        c = ws.cell(r, col)
        c.fill, c.border, c.font = fill_tot, b_tot, f_bold
    ws.cell(r, 2, "TOTAL")
    # Con porcentajes, la suma de «% partida» es la cobertura; el acumulado no se suma.
    sumas = [(6, NUM)] + ([(7, "0.00%")] if x else []) + [(9 + x, NUM), (12 + x, NUM_DESV)]
    for col, fmt in sumas:
        L = get_column_letter(col)
        c = ws.cell(r, col, f"=SUM({L}{first}:{L}{last})")
        c.number_format = fmt
    ws.row_dimensions[r].height = 18


def leyenda(ws, r, extra=()):
    textos = list(extra) + [
        "Celdas en crema: a rellenar por el jefe de obra (medición y precio revisados, estado y observaciones).",
        "Texto azul: dato de Sigrid. Texto verde: enlace a otra pestaña. Desviación = revisado − origen; en rojo, las bajadas.",
        f"Fuente: {FUENTE}.",
    ]
    for t in textos:
        ws.cell(r, 2, t).font = f_nota
        r += 1
    return r


# ---------------- REVISIÓN INSTALACIONES ----------------
wsi = wb.active
wsi.title = "REVISIÓN INSTALACIONES"
nci = cabecera_revision(wsi, "Revisión de instalaciones", "ESTUDIO OFICINA TÉCNICA", ["Observaciones"])
r = DS
for cap in sorted(inst_por_cap, key=clave_natural):
    v = round(inst_por_cap[cap], 2)
    fila(wsi, r, cap, INST_CAPS.get(cap) or DESC_SUB.get(cap, cap), "UD", 1, v, v, nci)
    r += 1
INST_TOT = r
totales(wsi, r, DS, r - 1, nci)
leyenda(wsi, r + 2, ["Cada capítulo de instalaciones se revisa como partida alzada; su total alimenta la partida 00.00 de la revisión de coste directo."])

# ---------------- REVISIÓN CD ----------------
wsc = wb.create_sheet("REVISIÓN CD", 0)
ncd = cabecera_revision(wsc, "Revisión de coste directo · Formato ABC", "ESTUDIO OFICINA TÉCNICA",
                        ["Observaciones medición", "Observaciones precio"], porcentajes=True)
fila(wsc, DS, "00.00", "PARTIDA ALZADA INSTALACIONES", "PA", 1, pa, pa, ncd,
     med_rev=1, pre_rev=f"='REVISIÓN INSTALACIONES'!I{INST_TOT}", porcentajes=True)
wsc.cell(DS, 10).font = f_link  # precio revisado de la 00.00 (columna J)
wsc.cell(DS, 10).fill = NOFILL
for col in (1, 2, 3):
    wsc.cell(DS, col).font = f_cap
wsc.cell(DS, 1).comment = Comment(
    "Suma de los capítulos de instalaciones; el detalle se revisa en la pestaña REVISIÓN INSTALACIONES.", "ABC")
r = DS + 1
for p in sel:
    fila(wsc, r, p["codigo_partida"], p["descripcion_corta"], p["unidad_medida"],
         p["cantidad"], p["precio"], p["importe"], ncd, porcentajes=True)
    r += 1
CD_TOT = r
totales(wsc, r, DS, r - 1, ncd, porcentajes=True)
r += 1
wsc.cell(r, 2, "% del coste directo con instalaciones cubierto por esta revisión").font = f_nota
COB = wsc.cell(r, 6)
COB.number_format, COB.font = "0.00%", f_bold
leyenda(wsc, r + 2, [f"Partidas listadas: las de mayor importe hasta alcanzar el {UMBRAL:.0%} del coste directo con "
                     "instalaciones (se incluye la que cruza el umbral)."])

# ---------------- REVISIÓN CI ----------------
wsx = wb.create_sheet("REVISIÓN CI", 1)
ncx = cabecera_revision(wsx, "Revisión de coste indirecto", "PLANIFICADO", ["Observaciones"])
r = DS
for cod, desc, um, med, pre, imp, es_cap in ci_rows:
    fila(wsx, r, cod, desc, um, med, pre, imp, ncx, capitulo=bool(es_cap))
    r += 1
CI_TOT = r
totales(wsx, r, DS, r - 1, ncx)
leyenda(wsx, r + 2)

# ---------------- RESUMEN ----------------
wsr = wb.create_sheet("RESUMEN")
banda(wsr, 5, "Resumen económico de la obra")
for col, w in zip("ABCDE", (30, 18, 18, 18, 52)):
    wsr.column_dimensions[col].width = w


def cab_tabla(fila_n, textos):
    for i, t in enumerate(textos, 1):
        c = wsr.cell(fila_n, i, t)
        c.font, c.fill, c.alignment, c.border = f_head, fill_head, CENTER, b_head
    wsr.row_dimensions[fila_n].height = 20


cab_tabla(6, ["PRESUPUESTO DE COSTE", "INICIAL OBRA", "REVISIÓN J.O.", "DESVIACIÓN", "Origen del dato"])
cd_sin_inst = round(total_cd_inst - pa, 2)
filas_coste = [
    ("Coste directo", cd_sin_inst, f"='REVISIÓN CD'!K{CD_TOT}-'REVISIÓN CD'!K{DS}", True,
     "Todo el coste directo sin instalaciones (no solo las partidas ABC)"),
    ("Instalaciones", f"='REVISIÓN INSTALACIONES'!F{INST_TOT}", f"='REVISIÓN INSTALACIONES'!I{INST_TOT}", False,
     "Pestaña REVISIÓN INSTALACIONES"),
    ("Coste indirecto", f"='REVISIÓN CI'!F{CI_TOT}", f"='REVISIÓN CI'!I{CI_TOT}", False,
     "Pestaña REVISIÓN CI"),
    ("Proporcionales", cfg["proporcionales"], "=$B$19*C14", True,
     "Inicial: capítulo CP del master. Revisión: % sobre la venta revisada"),
]
for i, (lab, ini, jo, es_input, nota) in enumerate(filas_coste, 7):
    wsr.cell(i, 1, lab)
    wsr.cell(i, 2, ini)
    wsr.cell(i, 3, jo)
    wsr.cell(i, 4, f"=C{i}-B{i}")
    wsr.cell(i, 5, nota)
    for col in range(1, 6):
        c = wsr.cell(i, col)
        c.border, c.font = b_cell, f_norm
        c.alignment = Alignment(vertical="center", wrap_text=(col == 5))
        if 2 <= col <= 4:
            c.number_format = NUM_DESV if col == 4 else NUM
    wsr.cell(i, 2).font = f_input if es_input else f_link
    wsr.cell(i, 3).font = f_norm if lab == "Proporcionales" else f_link
    wsr.cell(i, 5).font = f_nota
    wsr.row_dimensions[i].height = 18
wsr.cell(11, 1, "TOTAL GASTO")
wsr.cell(11, 2, "=SUM(B7:B10)")
wsr.cell(11, 3, "=SUM(C7:C10)")
wsr.cell(11, 4, "=C11-B11")
for col in range(1, 6):
    c = wsr.cell(11, col)
    c.fill, c.border, c.font = fill_tot, b_tot, f_bold
    if 2 <= col <= 4:
        c.number_format = NUM_DESV if col == 4 else NUM
wsr.row_dimensions[11].height = 20

cab_tabla(13, ["RESULTADO", "INICIAL OBRA", "REVISIÓN J.O.", "DESVIACIÓN", "Origen del dato"])
wsr["A14"], wsr["B14"], wsr["D14"], wsr["E14"] = "Total venta", cfg["venta"], "=C14-B14", \
    "Master de venta, sin coeficientes. La revisión la rellena Control de Costes"
wsr["A15"], wsr["B15"], wsr["C15"], wsr["D15"] = "Total gasto", "=B11", "=C11", "=C15-B15"
wsr["A16"], wsr["B16"], wsr["C16"], wsr["D16"] = "RESULTADO", "=B14-B15", "=C14-C15", "=C16-B16"
for i in (14, 15, 16):
    for col in range(1, 6):
        c = wsr.cell(i, col)
        c.border, c.font = b_cell, f_norm
        if 2 <= col <= 4:
            c.number_format = NUM_DESV
    wsr.row_dimensions[i].height = 18
wsr["B14"].font = f_input
wsr["C14"].fill = fill_jo
wsr["E14"].font = f_nota
for col in range(1, 6):
    c = wsr.cell(16, col)
    c.fill, c.border, c.font = fill_cap, b_tot, Font(name=FUENTE_TXT, size=10, bold=True, color=ROJO_OSC)
    if 2 <= col <= 4:
        c.number_format = NUM_DESV
wsr.row_dimensions[16].height = 22

cab_tabla(18, ["INDICADORES", "VALOR"])
wsr["A19"], wsr["B19"] = "Proporcionales sobre venta", "=B10/B14"
wsr["A20"], wsr["B20"] = "Margen inicial sobre venta", "=B16/B14"
wsr["A21"], wsr["B21"] = "Coste directo con instalaciones", "=B7+B8"
wsr["A22"], wsr["B22"] = "Cobertura de la revisión de coste directo", f"='REVISIÓN CD'!F{CD_TOT}/B21"
for i in range(19, 23):
    for col in (1, 2):
        c = wsr.cell(i, col)
        c.border, c.font = b_cell, f_norm
    wsr.cell(i, 2).number_format = "0.00%"
wsr["B21"].number_format = NUM
COB.value = "=RESUMEN!B22"
wsr["A24"] = f"Fuente: {FUENTE}."
wsr["A24"].font = f_nota
wsr.page_setup.orientation = "portrait"

# ---------------- PLANING VALORADO ----------------
wsp = wb.create_sheet("PLANING VALORADO")
banda(wsp, 8, "Planning valorado")
wsp["A6"] = "Pendiente de definir con Control de Costes qué contiene esta pestaña."
wsp["A6"].font = f_nota
wsp.column_dimensions["A"].width = 60

wb.active = 0
wb.calculation.fullCalcOnLoad = True  # Excel recalcula al abrir
wb.save(out_path)

no_encontrados = sorted(set(INST_CAPS) - caps_con_partidas)
total_ci = round(sum(r[5] or 0 for r in ci_rows), 2)
print(json.dumps({
    "fichero": out_path,
    "partidas_abc": len(sel),
    "importe_abc_con_instalaciones": round(acc, 2),
    "cobertura": round(acc / total_cd_inst, 5),
    "coste_directo_con_instalaciones": total_cd_inst,
    "coste_directo_sin_instalaciones": cd_sin_inst,
    "instalaciones": pa,
    "capitulos_instalaciones_encontrados": sorted(caps_con_partidas, key=clave_natural),
    "filas_pestana_instalaciones": len(inst_por_cap),
    "capitulos_instalaciones_sin_partidas": no_encontrados,
    "coste_indirecto": total_ci,
    "lineas_ci": sum(1 for r in ci_rows if not r[6]),
    "proporcionales": cfg["proporcionales"],
    "venta": cfg["venta"],
    "resultado_inicial": round(cfg["venta"] - (total_cd_inst + total_ci + cfg["proporcionales"]), 2),
}, ensure_ascii=False, indent=1))
