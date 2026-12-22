"""Paso 1. Incurrido a origen de POSTV2: compara Sigrid con el archivo del mes anterior.

  python paso1_origen.py --base <detalle mes anterior>.xlsx --lineas l1.json l2.json ... \
      --control ctrl.json --partidas partidas.json --corte 2026-11-30 --salida <detalle>.xlsx \
      [--cierre <detalle del cierre anterior>.xlsx] [--ejercicio-nuevo] \
      [--columna-mes nuevos|variacion] [--fecha-datos 17/12/2026] [--informe informe1.json]

Con las líneas puestas al día con Sigrid en tiempo real (tiempo_real.py mezcla):

  python paso1_origen.py --base ... --lineas lineas_al_dia.json --control control_tr.json --tiempo-real informe_tr.json ...
"""
import argparse
import collections
import copy
import datetime as dt
import re

import openpyxl
from openpyxl.comments import Comment
from openpyxl.formula.translate import Translator, TranslatorError
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as L

from aldia import guarda_al_dia
from comun import *  # noqa: F401,F403

T_NOINC = "Líneas de Sigrid que NO se incluyen (decisión de Control de Costes)"
T_EXCL = "Facturas excluidas del detalle por estar computadas en el cierre anterior"


def secciones(ws, prefijos):
    """Lee de la hoja CAMBIOS las listas que hay que arrastrar de un mes a otro."""
    out, act, cab = collections.defaultdict(list), None, False
    for r in range(1, ws.max_row + 1):
        a = ws.cell(r, 1).value
        s = str(a or "")
        p = next((k for k, pre in prefijos.items() if any(s.startswith(x) for x in pre)), None)
        if p:
            act, cab = p, True
            continue
        if not act:
            continue
        if cab:
            cab = False
            if s == "Pestaña":
                continue
        if not s or s.startswith("TOTAL"):
            act = None
            continue
        v = [ws.cell(r, c).value for c in range(1, 9)]
        out[act].append(dict(pest=v[0], fecha=v[1], codigo=str(v[2]), entidad=v[3], desc=v[4] or "",
                             importe=r2(v[5]), motivo=v[6] or "", albaran=v[7] or ""))
    return out


def coge(lista, cond):
    for i, x in enumerate(lista):
        if cond(x):
            return lista.pop(i)
    return None


def casa(base, sig):
    """Casa las líneas del archivo base con las de Sigrid de la misma obra.

    Devuelve (casadas [(base, sigrid, estado, diferencia)], nuevas, desaparecidas).
    """
    base, sig, ok = list(base), list(sig), []

    def pasada(cond, estado):
        for s in list(sig):
            b = coge(base, lambda b: cond(b, s))
            if b:
                sig.remove(s)
                ok.append((b, s, estado, 0.0))

    pasada(lambda b, s: (b["codigo"], b["desc"], b["importe"]) == (s["codigo"], s["desc"], s["importe"]), "")
    pasada(lambda b, s: (b["codigo"], b["importe"]) == (s["codigo"], s["importe"]), "")

    # Albarán facturado en varias veces: sus facturas + lo que quede pendiente = el albarán del mes anterior
    for b in list(base):
        fs = [f for f in sig if f["albaran"] == b["codigo"] and f["desc"] == b["desc"]]
        p = next((x for x in sig if x["origen"] == "ALBARAN" and (x["codigo"], x["desc"]) == (b["codigo"], b["desc"])), None)
        if not fs or (len(fs) == 1 and not p):
            continue
        if abs(sum(f["importe"] for f in fs) + (p["importe"] if p else 0) - b["importe"]) < 0.005:
            base.remove(b)
            for f in fs:
                sig.remove(f)
                ok.append((b, f, SUSTITUYE, 0.0))
            if p:
                sig.remove(p)
                ok.append((dict(b, obs=f"Resto pendiente de facturar; el mes anterior figuraba por {b['importe']:.2f} €",
                                importe=p["importe"], cantidad=p["cantidad"]), p, "", 0.0))

    # Factura que sustituye a un albarán que estaba en el archivo base
    for cond in (lambda b, s: b["desc"] == s["desc"] and b["importe"] == s["importe"],
                 lambda b, s: b["importe"] == s["importe"],
                 lambda b, s: b["desc"] == s["desc"],
                 lambda b, s: True):
        for s in list(sig):
            if not s["albaran"]:
                continue
            b = coge(base, lambda b: b["codigo"] == s["albaran"] and cond(b, s))
            if b:
                sig.remove(s)
                ok.append((b, s, SUSTITUYE, r2(s["importe"] - b["importe"])))

    # Mismo documento y concepto con otro importe (parte revalorizado, albarán corregido)
    pares = sorted(((abs(b["importe"] - s["importe"]), i, j) for i, b in enumerate(base) for j, s in enumerate(sig)
                    if (b["codigo"], b["desc"]) == (s["codigo"], s["desc"])))
    ib, js = set(), set()
    for _, i, j in pares:                    # primero las parejas de importe más parecido
        if i not in ib and j not in js:
            ib.add(i)
            js.add(j)
            ok.append((base[i], sig[j], MODIFICADO, r2(sig[j]["importe"] - base[i]["importe"])))
    base = [b for i, b in enumerate(base) if i not in ib]
    sig = [s for j, s in enumerate(sig) if j not in js]
    return ok, sig, base


def linea_sigrid(x, obra, estado, obs="", tp=None):
    return dict(fecha=fecha(x["fecha_ef"]), codigo=x["codigo"], entidad=x["entidad"], desc=x["desc"],
                cantidad=x["cantidad"], precio=x["precio"], importe=x["importe"], tipo=tp or tipo(x),
                obra=obra, estado=estado, obs=obs)


def limpia(ws, desde):
    """Vacía la hoja desde una fila (valores, comentarios y formato)."""
    for clave in [q for q in ws._cells if q[0] >= desde]:
        cel = ws._cells[clave]
        if cel.comment:
            cel.comment = None
        del ws._cells[clave]


def escribe_pestana(ws, p, lineas, hasta, cabecera, anio_ant, con_notas=True):
    """Reescribe detalle, pie y notas de una pestaña conservando el formato que ya tiene."""
    est = [copy.copy(ws.cell(p.ini, c)._style) for c in range(1, 13)]
    alto = ws.row_dimensions[p.ini].height
    ph = p.hasta or p.total
    pie_h = [copy.copy(ws.cell(ph, c)._style) for c in range(1, 13)]
    pie_t = [copy.copy(ws.cell(p.total, c)._style) for c in range(1, 13)]
    txt_t = ws.cell(p.total, 1).value
    notas = []
    for r in range(p.total + 1, (ws.max_row if con_notas else 0) + 1):
        notas.append([(c.column, c.value, copy.copy(c._style), copy.copy(c.comment)) for c in ws[r]
                      if c.value is not None or c.has_style])
    while notas and not any(v is not None for _, v, _, _ in notas[-1]):
        notas.pop()
    com_h = copy.copy(ws.cell(p.hasta, 8).comment) if p.hasta else None
    limpia(ws, p.ini)
    r = p.ini
    for x in lineas:
        v = [None, x["fecha"], x["codigo"], x["entidad"], x["desc"], x["cantidad"], x["precio"],
             x["importe"], x["tipo"], x["obra"], x["estado"] or None, x["obs"] or None]
        for c, val in enumerate(v, start=1):
            cel = ws.cell(r, c, val)
            cel._style = copy.copy(est[c - 1])
        ws.cell(r, 2).number_format = "dd/mm/yyyy"
        pinta([ws.cell(r, c) for c in range(2, 13)], x["estado"])
        if alto:
            ws.row_dimensions[r].height = alto
        r += 1
    fin = max(r - 1, p.ini)
    ws.cell(p.rot, 8).value = f"=SUM(H{p.ini}:H{fin})"
    r = fin + 2
    for c in range(1, 13):
        ws.cell(r, c)._style = copy.copy(pie_h[c - 1])
        ws.cell(r + 1, c)._style = copy.copy(pie_t[c - 1])
    ws.cell(r, 1).value = f" · Incurrido a origen hasta 31/12/{anio_ant}"
    ws.cell(r, 8).value = hasta
    ws.cell(r, 8).comment = com_h
    ws.cell(r + 1, 1).value = txt_t
    ws.cell(r + 1, 8).value = f"=H{p.rot}+H{r}"
    nueva_total = r + 1
    for i, fila in enumerate(notas, start=1):
        for col, val, st, com in fila:
            o, d = f"{L(col)}{p.total + i}", f"{L(col)}{nueva_total + i}"
            if isinstance(val, str) and val.startswith("="):
                try:
                    val = Translator(val, origin=o).translate_formula(d)
                except TranslatorError:
                    val = f"(fórmula del mes anterior: {val[1:]})"
            ws[d].value, ws[d]._style, ws[d].comment = val, st, com
    cab = ws.cell(5, 1).value or ""
    if "\n" in cab:
        ws.cell(5, 1).value = f"{cabecera}\n" + cab.split("\n", 1)[1]
    else:
        ws.cell(5, 1).value = cabecera
    ws.auto_filter.ref = None
    return nueva_total


def inserta_fila_cuadro(ws, k, nombre, tot):
    """Fila nueva en el cuadro, en su orden, copiando el formato de la vecina."""
    pos = tot
    for r in range(5, tot):
        a = ws.cell(r, 1).value
        if a is not None and (int(re.match(r"\d+", nk(a))[0]), nk(a)) > (int(re.match(r"\d+", k)[0]), k):
            pos = r
            break
    mc = ws.max_column
    for r in range(ws.max_row, pos - 1, -1):
        for c in range(1, mc + 1):
            s, d = ws.cell(r, c), ws.cell(r + 1, c)
            v = s.value
            if isinstance(v, str) and v.startswith("="):
                v = Translator(v, origin=s.coordinate).translate_formula(d.coordinate)
            d.value, d._style = v, copy.copy(s._style)
            com = copy.copy(s.comment)
            s.comment = None
            d.comment = com
        ws.row_dimensions[r + 1].height = ws.row_dimensions[r].height
    vec = pos - 1 if pos > 5 else pos + 1
    for c in range(1, mc + 1):
        d = ws.cell(pos, c)
        d.value, d._style = None, copy.copy(ws.cell(vec, c)._style)
    d = ws.cell(pos, 1, obra_celda(k) if k.isdigit() else re.sub(r"(\d+)(\D+)", r"\1-\2", k))
    ws.cell(pos, 2, nombre)
    ws.cell(pos, 5, f"=D{pos}-C{pos}")
    ws.cell(pos, 18, f"=SUM(F{pos}:Q{pos})")
    ws.cell(pos, 19, f"=R{pos}-E{pos}")
    return pos


def termino(celda, antes, ahora, v):
    """Cambia en la columna D solo el término de POSTV2; el resto (otras obras, ajustes) se respeta.

    v es el valor actual de la celda (si es una fórmula con referencias, el que guardó Excel).
    """
    txt = celda.value
    if txt in (None, "") or abs(v - antes) < 0.005:
        return ahora
    if isinstance(txt, str) and re.fullmatch(r"=[-+*/.\d\s]+", txt) and antes:
        ts = re.findall(r"[-+]?[^-+=]+", txt.replace(" ", ""))
        for i, t in enumerate(ts):
            if abs(valor(t) - antes) < 0.005:
                ts[i] = f"{ahora:+}" if i else repr(ahora)
                return "=" + "".join(ts)
    return f"={ahora!r}{r2(v - antes):+.2f}"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--base", required=True)
    ap.add_argument("--lineas", nargs="+", required=True)
    ap.add_argument("--control", required=True)
    ap.add_argument("--partidas", required=True)
    ap.add_argument("--corte", required=True)
    ap.add_argument("--salida", required=True)
    ap.add_argument("--cierre")
    ap.add_argument("--ejercicio-nuevo", action="store_true")
    ap.add_argument("--inicio", help="primer día del ejercicio (por defecto, el 1 de enero del corte)")
    ap.add_argument("--columna-mes", choices=["nuevos", "variacion"], default="nuevos")
    ap.add_argument("--fecha-datos", default="")
    ap.add_argument("--tiempo-real", metavar="informe_tr.json",
                    help="informe de tiempo_real.py mezcla: las líneas están puestas al día con Sigrid en tiempo real")
    ap.add_argument("--borradas", nargs="*", default=[], metavar="ORIGEN:LINEA_ID",
                    help="solo sin tiempo real: líneas que Control de Costes confirma que ha borrado hoy en Sigrid y el datamart aún trae")
    ap.add_argument("--informe", default="informe_paso1.json")
    a = ap.parse_args()
    tr, avisos_tr, a.leido_tr = None, [], None
    if a.tiempo_real:
        tr = json.load(open(a.tiempo_real, encoding="utf-8"))
        a.fecha_datos, a.leido_tr = tr["fecha_datos"], tr["leido"]

        def leido(p):
            try:
                d = json.load(open(p, encoding="utf-8"))
                return d.get("leido"), d.get("columnas", [])
            except (OSError, ValueError, AttributeError):
                return None, []
        if len(a.lineas) != 1 or leido(a.lineas[0])[0] != tr["leido"]:
            para("con --tiempo-real, --lineas tiene que ser el fichero que escribió «tiempo_real.py mezcla» en esa misma pasada "
                 "(lineas_al_dia.json), y solo ese: no las líneas del datamart.")
        if leido(a.control)[0] != tr["leido"] or "huella" not in leido(a.control)[1]:
            para("con --tiempo-real, --control tiene que ser el control de tiempo real de esa misma pasada (control_tr.json).")
        horas = (dt.datetime.now(dt.timezone.utc) - dt.datetime.fromisoformat(tr["leido"])).total_seconds() / 3600
        if horas > 3:
            avisos_tr = [f"Sigrid se leyó hace {horas:.0f} horas ({tr['sigrid_leido']}): si se ha seguido trabajando en Sigrid, repite la puesta al día."]
        if a.borradas:
            para("--borradas es para cuando no hay tiempo real: con las líneas al día, lo borrado en Sigrid ya no está.")

    corte = fecha(a.corte)
    inicio = fecha(a.inicio) if a.inicio else dt.datetime(corte.year, 1, 1)
    cab_mes = f"Hasta el {corte:%d/%m/%Y}"
    avisos = []

    # ---------- datos de Sigrid ----------
    datos, vistos = [], set()
    for f in a.lineas:
        for x in leer(f):
            id_ = (x["origen"], x["linea_id"])
            if id_ in vistos:
                para(f"la línea {id_} aparece dos veces: los tramos de la consulta se solapan.")
            vistos.add(id_)
            x["desc"] = (x.pop("descripcion") or "").strip()
            x["codigo"] = x["codigo"].strip()
            x["entidad"] = (x["entidad"] or "").strip()
            x["importe"] = r2(x["importe"])
            x["albaran"] = x["albaran"] or ""
            if fecha(x["fecha_ef"]) > corte:
                para(f"hay líneas posteriores al corte ({x['codigo']}, {x['fecha_ef']}): repite la consulta con el corte {a.corte}.")
            datos.append(x)
    ctrl = {nk(c["partida"]): c for c in leer(a.control)}
    suma, n = collections.Counter(), collections.Counter()
    for x in datos:
        suma[nk(x["partida"])] += x["importe"]
        n[nk(x["partida"])] += 1
    for k in set(ctrl) | set(suma):
        c = ctrl.get(k, dict(lineas=0, importe_lineas=0))
        if n[k] != c["lineas"] or abs(suma[k] - float(c["importe_lineas"])) > 0.02:
            para(f"obra {k}: tengo {n[k]} líneas y {suma[k]:.2f} €, pero Sigrid suma {c['lineas']} y "
                 f"{c['importe_lineas']} €. Falta o sobra algún tramo de la consulta.")
    nombres = {nk(p["partida"]): p for p in leer(a.partidas)}
    for b in a.borradas:
        o, i = b.upper().split(":")
        x = next((x for x in datos if x["origen"] == o and str(x["linea_id"]) == i), None)
        if not x:
            para(f"la línea borrada {b} no está en los datos de Sigrid.")
        datos.remove(x)
        avisos.append(f"{x['codigo']} ({x['desc']}, {x['importe']:.2f} €) se ha borrado en Sigrid después de la última carga: no se incluye.")
    por_obra = collections.defaultdict(list)
    for x in datos:
        por_obra[nk(x["partida"])].append(x)

    # ---------- archivo base ----------
    wb = openpyxl.load_workbook(a.base)
    num = Numeros(a.base)
    for h in ("TOTAL", CUADRO):
        if h not in wb.sheetnames:
            para(f"el archivo base no tiene la pestaña {h}. ¿Es el incurrido a origen?")
    pes = pestanas(wb, num)
    viejo = [ws for ws in wb.worksheets if ws.title.upper().startswith("CAMBIOS")]
    arrastre = collections.defaultdict(list)
    for ws in viejo:
        for k, v in secciones(ws, {"noinc": ("Líneas de Sigrid que NO se incluyen",),
                                   "excl": ("Facturas de ", "Facturas excluidas")}).items():
            arrastre[k] += v

    # líneas que Control de Costes quitó al revisar: estaban en la versión generada y ya no están
    tot_cierre, cierre = {}, collections.defaultdict(list)
    if CONTROL in wb.sheetnames:
        gen = collections.defaultdict(list)
        for r in wb[CONTROL].iter_rows(min_row=2, values_only=True):
            if r[0] == "META" and fecha(r[2]) >= corte:
                para(f"el archivo base ya es de {MESES[fecha(r[2]).month - 1]} de {fecha(r[2]).year}. "
                     "Para repetir un mes, la base es el archivo del mes anterior.")
            if r[0] == "CIERRE":
                tot_cierre[str(r[1])] = r2(r[4])
            elif r[0] == "CIERRE_LINEA":
                cierre[str(r[1])].append(dict(codigo=r[2], desc=r[3] or "", importe=r2(r[4]), fecha=r[6], entidad=r[7]))
            elif r[0] == "LINEA":
                gen[str(r[1])].append(r)
        for k, rs in gen.items():
            if k not in pes:
                continue
            hay = [dict(x) for x in pes[k].lineas]
            faltan = [r for r in rs if not coge(hay, lambda x: (x["codigo"], x["desc"], x["importe"])
                                                == (r[2], r[3] or "", r2(r[4])))]
            for r in faltan:
                if coge(hay, lambda x: (x["codigo"], x["desc"]) == (r[2], r[3] or "")):
                    continue                      # no la quitó: le cambió el importe
                arrastre["noinc"].append(dict(pest=pes[k].ws.title, fecha=r[6], codigo=r[2], entidad=r[7], desc=r[3] or "",
                                              importe=r2(r[4]), albaran="",
                                              motivo="Quitada por Control de Costes al revisar el mes anterior"))
        del wb[CONTROL]
    # el TOTAL y las pestañas del archivo base tienen que decir lo mismo
    tb = collections.Counter()
    for r in wb["TOTAL"].iter_rows(min_row=2, max_col=9, values_only=True):
        if r[6] is not None:
            tb[nk(r[8])] += r2(r[6]) if isinstance(r[6], (int, float)) else 0
    kt = {nk(p.lineas[0]["obra"]): k for k, p in pes.items() if p.lineas}
    for kk, v in tb.items():
        k = kt.get(kk)
        if k and abs(v - pes[k].detalle) > 0.02:
            avisos.append(f"{pes[k].ws.title}: en el archivo base, la pestaña suma {pes[k].detalle:.2f} € y la hoja TOTAL "
                          f"{v:.2f} €. He usado la pestaña; revisa si se borró alguna línea sin querer.")

    if a.ejercicio_nuevo:
        cierre.clear()
        for k, p in pes.items():
            cierre[k] = p.lineas
            tot_cierre[k] = p.total_v
    elif a.cierre:
        for k, p in pestanas(openpyxl.load_workbook(a.cierre), Numeros(a.cierre)).items():
            cierre[k] = p.lineas

    # ---------- comparación obra por obra ----------
    res, ajustes, fuera, noinc, excl, dudas, tarde = {}, [], [], [], [], [], set()
    plantilla = min(pes.values(), key=lambda p: ws_merges(p))
    claves = sorted(set(pes) | set(por_obra), key=lambda k: (int(re.match(r"\d+", k)[0]), k))
    for k in claves:
        p = pes.get(k)
        nom = p.ws.title if p else f"{(nombres.get(k) or {}).get('partida', k).replace('-', '')}PV"
        sig = list(por_obra.get(k, []))
        base = [] if a.ejercicio_nuevo else [dict(x) for x in (p.lineas if p else [])]
        obra = base[0]["obra"] if base else (p.lineas[0]["obra"] if p and p.lineas else obra_celda(k))

        # 1) lo que ya se decidió dejar fuera
        for e in [e for e in arrastre["noinc"] if e["pest"] == nom]:
            s = coge(sig, lambda s: (s["codigo"], s["desc"], s["importe"]) == (e["codigo"], e["desc"], e["importe"]))
            if s:
                noinc.append(dict(e, pest=nom))
                continue
            s = coge(sig, lambda s: s["albaran"] == e["codigo"] and s["desc"] == e["desc"]
                     and s["importe"] == e["importe"])
            if s:
                noinc.append(dict(e, pest=nom, codigo=s["codigo"], albaran=e["codigo"],
                                  motivo=f"{e['motivo']}. OJO: el albarán {e['codigo']} ya está facturado; confirmar que sigue fuera"))
                avisos.append(f"{nom}: el albarán {e['codigo']} estaba excluido y ahora está facturado en {s['codigo']} "
                              f"({s['importe']:.2f} €). Sigue fuera hasta que se confirme.")
            elif e["fecha"] and fecha(e["fecha"]) < inicio:
                noinc.append(dict(e, pest=nom))          # de otro ejercicio: la decisión se conserva
        # 2) facturas ya computadas en el cierre anterior
        for e in [e for e in arrastre["excl"] if e["pest"] == nom]:
            s = coge(sig, lambda s: (s["codigo"], s["desc"], s["importe"]) == (e["codigo"], e["desc"], e["importe"]))
            if s:
                excl.append(e)
        if cierre.get(k):
            cc = [dict(x) for x in cierre[k]]
            for cond in (lambda c, s: c["codigo"] == s["codigo"] and c["desc"] == s["desc"] and c["importe"] == s["importe"],
                         lambda c, s: c["codigo"] == s["codigo"] and c["importe"] == s["importe"],
                         lambda c, s: s["albaran"] and c["codigo"] == s["albaran"] and c["importe"] == s["importe"],
                         lambda c, s: s["albaran"] and c["codigo"] == s["albaran"] and c["desc"] == s["desc"]):
                for s in list(sig):
                    if any((b["codigo"], b["desc"], b["importe"]) == (s["codigo"], s["desc"], s["importe"]) for b in base):
                        continue
                    c = coge(cc, lambda c: cond(c, s))
                    if c:
                        sig.remove(s)
                        por_alb = c["codigo"] == s["albaran"]
                        if max(fecha(s["fecha_doc"]), fecha(s["fecha_ef"])) < inicio:
                            continue                     # del ejercicio cerrado y ya computada: nada que anotar
                        excl.append(dict(pest=nom, fecha=fecha(s["fecha_doc"]), codigo=s["codigo"], entidad=s["entidad"],
                                         desc=s["desc"], importe=s["importe"], albaran=s["albaran"],
                                         motivo=f"Factura del albarán {s['albaran']} incluido en el cierre" if por_alb
                                         else "Incluida en el cierre anterior"))
                        d = r2(s["importe"] - c["importe"])
                        if abs(d) >= 0.01:
                            avisos.append(f"{nom}: {s['codigo']} está en el cierre por {c['importe']:.2f} € y hoy son "
                                          f"{s['importe']:.2f} €. Se respeta el cierre; diferencia de {d:+.2f} €.")
        # 3) de albaranes del año anterior, si no estaban ya en el archivo base
        for s in [s for s in sig if fecha(s["fecha_ef"]) < inicio]:
            if any((b["codigo"], b["importe"]) == (s["codigo"], s["importe"]) for b in base):
                continue
            if cierre:
                tarde.add(id(s))   # con el cierre delante: no estaba computada, entra en el ejercicio en curso
                continue
            sig.remove(s)
            dudas.append(dict(pest=nom, fecha=fecha(s["fecha_doc"]), codigo=s["codigo"], entidad=s["entidad"],
                              desc=s["desc"], importe=s["importe"], albaran=s["albaran"],
                              motivo="Factura de un albarán del año anterior: hace falta el archivo de cierre para saber si ya se computó"))

        ok, nuevas, des = casa(base, sig)
        out = []
        for b, s, est, dif in ok:
            if est == "":
                out.append(dict(b, estado=""))
                continue
            obs = f"Sustituye al albarán {b['codigo']}" if est == SUSTITUYE else f"Importe anterior: {b['importe']:.2f} €"
            if est == SUSTITUYE:
                fuera.append(dict(pest=nom, fecha=b["fecha"], codigo=b["codigo"], entidad=b["entidad"], desc=b["desc"],
                                  importe=b["importe"], motivo="Albarán facturado -> sustituido por su factura", por=s["codigo"]))
                if abs(dif) >= 0.01:
                    obs += f", que figuraba por {b['importe']:.2f} €"
            out.append(linea_sigrid(s, obra, est, obs, b["tipo"]))
            if abs(dif) >= 0.01:
                ajustes.append(dict(k=k, pest=nom, fecha=fecha(s["fecha_ef"]), codigo=s["codigo"], entidad=s["entidad"],
                                    desc=s["desc"], importe=dif, tipo=b["tipo"], obra=obra,
                                    motivo=("Factura distinta de su albarán" if est == SUSTITUYE else "Documento modificado")
                                    + f": antes {b['importe']:.2f} €, ahora {s['importe']:.2f} €"))
        for s in nuevas:
            obs = ""
            if id(s) in tarde:
                avisos.append(f"{nom}: {s['codigo']} ({s['importe']:.2f} €, {dmy(s['fecha_ef'])}) es del ejercicio anterior y no estaba en "
                              "el cierre. Entra como NUEVO.")
            if s["origen"] in ("FACTURA", "ABONO") and fecha(s["fecha_doc"]) > corte:
                obs = (f"Factura posterior al {corte:%d/%m}: se computa por la fecha del albarán "
                       f"{s['albaran']} ({dmy(s['fecha_ef'])})")
            elif fecha(s["fecha_ef"]) < dt.datetime(corte.year, corte.month, 1):
                obs = f"Documento con fecha {dmy(s['fecha_ef'])} que entra ahora"
            out.append(linea_sigrid(s, obra, NUEVO, obs))
        for b in des:
            otra = next((q for q, v in por_obra.items() if q != k and any(
                (x["codigo"], x["desc"], x["importe"]) == (b["codigo"], b["desc"], b["importe"]) for x in v)), None)
            mot = f"Reimputada en Sigrid a la obra {otra}" if otra else "Ya no figura en POSTV2 (anulada o llevada a otra obra)"
            fuera.append(dict(pest=nom, fecha=b["fecha"], codigo=b["codigo"], entidad=b["entidad"], desc=b["desc"],
                              importe=b["importe"], motivo=mot, por=""))
            ajustes.append(dict(k=k, pest=nom, fecha=b["fecha"], codigo=b["codigo"], entidad=b["entidad"], desc=b["desc"],
                                importe=-b["importe"], tipo=b["tipo"], obra=obra, motivo=mot))
        if not p and not out:
            continue
        orden = {id(x): i for i, x in enumerate(out)}
        out.sort(key=lambda x: (fecha(x["fecha"]) if x["fecha"] else inicio, x["codigo"], orden[id(x)]))
        sigr_ant = r2((ctrl.get(k) or {}).get("origen_anterior", 0))
        if a.ejercicio_nuevo:
            hasta = tot_cierre.get(k, sigr_ant)
        elif p:
            hasta = p.hasta_v if p.hasta else 0
        else:
            hasta = tot_cierre.get(k, sigr_ant)
        # «hasta 31/12» debe ser lo de Sigrid a esa fecha, menos las facturas de este ejercicio que vienen de
        # albaranes anteriores (van en el detalle) y más las de este ejercicio que ya computó el cierre
        dentro = sum(s["importe"] for s in [o[1] for o in ok] + nuevas if fecha(s["fecha_ef"]) < inicio)
        ya = sum(e["importe"] for e in excl if e["pest"] == nom and en_ejercicio(e, por_obra[k], inicio))
        ya -= sum(e["importe"] for e in noinc if e["pest"] == nom and e["fecha"] and fecha(e["fecha"]) < inicio)
        dif_h = r2(valor(hasta) - (sigr_ant - dentro + ya))
        if abs(dif_h) > 0.02:
            avisos.append(f"{nom}: «hasta 31/12/{inicio.year - 1}» es {valor(hasta):.2f} € en el archivo y saldrían "
                          f"{valor(hasta) - dif_h:.2f} € de Sigrid ({dif_h:+.2f} €). Se mantiene el del archivo."
                          + (" Puede ser un documento grabado o anulado después del cierre: búscalo." if a.ejercicio_nuevo else ""))
        antes = r2(valor(hasta)) if a.ejercicio_nuevo or not p else p.total_v
        det = r2(sum(x["importe"] for x in out))
        res[k] = dict(p=p, nom=nom, out=out, hasta=hasta, antes=antes, total=r2(det + valor(hasta)), det=det, obra=obra,
                      nuevas=r2(sum(x["importe"] for x in out if x["estado"] == NUEVO)),
                      n_nuevas=sum(x["estado"] == NUEVO for x in out),
                      ajuste=r2(sum(x["importe"] for x in ajustes if x["k"] == k)),
                      creada=p is None)

    # ---------- escritura ----------
    for k, v in res.items():               # primero se crean las pestañas nuevas, con la plantilla intacta
        if v["p"] is None:
            ws = wb.copy_worksheet(plantilla.ws)
            ws.title = v["nom"]
            nom_obra = (nombres.get(k) or {}).get("descripcion_corta", "")
            cod = (nombres.get(k) or {}).get("partida", k)
            ws.cell(plantilla.rot, 1).value = f"      {cod} · {nom_obra}"
            limpia(ws, plantilla.total + 1)
            ws.cell(5, 1).value = f"{cab_mes}\nCapítulos-Partidas {cod}"
            v["p"] = Pestana(ws)
            sigs = [h for h in wb.worksheets if re.fullmatch(r"\d+\w*-?PV", h.title) and h is not ws and h.title > v["nom"]]
            wb.move_sheet(ws, wb.index(sigs[0] if sigs else wb["TOTAL"]) - wb.index(ws))
    for k, v in res.items():
        p = v["p"]
        v["ws"] = p.ws
        if a.ejercicio_nuevo and not v["out"]:
            del wb[p.ws.title]
            continue
        escribe_pestana(p.ws, p, v["out"], v["hasta"], cab_mes, inicio.year - 1,
                        con_notas=not a.ejercicio_nuevo)
        p.ws.sheet_properties.tabColor = "FF00B050" if v["n_nuevas"] else None

    vivas = {k: v for k, v in res.items() if not (a.ejercicio_nuevo and not v["out"])}
    rehaz_total(wb, [x for v in vivas.values() for x in v["out"]])

    # cuadro TOTAL INCURRIDO OBRAS
    ws = wb[CUADRO]
    filas, tot = filas_cuadro(ws)
    vc = {(k, c): num(ws.cell(r, c)) for k, r in filas.items() for c in (3, 4, *range(6, 18))}   # valores del cuadro
    sc = r2(sum(vc[k, 3] for k in filas))
    if isinstance(ws.cell(tot, 3).value, (int, float)) and abs(ws.cell(tot, 3).value - sc) > 1 and not a.ejercicio_nuevo:
        avisos.append(f"{CUADRO}: el total de la columna C es un número fijo, {ws.cell(tot, 3).value:.2f} €, y sus filas suman {sc:.2f} €. No lo he tocado.")
    if a.ejercicio_nuevo:
        for k in filas:
            vc[k, 3] = vc[k, 4]
            vc.update({(k, c): 0.0 for c in range(6, 18)})
        for r in range(5, tot):
            ws.cell(r, 3).value = ws.cell(r, 4).value
            for c in range(6, 18):
                ws.cell(r, c).value, ws.cell(r, c).comment = None, None
        ws.cell(4, 3).value = f"Incurrido Origen 31/12/{inicio.year - 1}"
        ws.cell(4, 4).value = f"Incurrido Origen 31/12/{inicio.year}"
        ws.cell(4, 5).value = f"Incurrido parcial {inicio.year}"
        for c in range(6, 18):
            ws.cell(4, c).value = dt.datetime(inicio.year, c - 5, 1)
    col = next((c for c in range(6, 18) if isinstance(ws.cell(4, c).value, dt.datetime)
                and (ws.cell(4, c).value.year, ws.cell(4, c).value.month) == (corte.year, corte.month)), None)
    if not col:
        para(f"el cuadro no tiene la columna de {MESES[corte.month - 1]} de {corte.year}. "
             "Si empieza un ejercicio, usa --ejercicio-nuevo con el archivo de diciembre.")
    creadas = []
    for k, v in res.items():
        if k not in filas:
            if not v["out"]:
                avisos.append(f"{v['nom']}: no tiene fila en {CUADRO}.")
                continue
            nombre = (nombres.get(k) or {}).get("descripcion_corta", v["nom"])
            r = inserta_fila_cuadro(ws, k, nombre, tot)
            creadas.append(k)
            filas, tot = filas_cuadro(ws)
            if valor(v["hasta"]):
                ws.cell(r, 3).value = r2(valor(v["hasta"]))
            vc.update({(k, c): 0.0 for c in (3, 4, *range(6, 18))})
            vc[k, 3] = r2(valor(v["hasta"]))
        r = filas[k]
        if abs(v["total"] - v["antes"]) >= 0.005 or ws.cell(r, 4).value is None:
            ws.cell(r, 4).value = termino(ws.cell(r, 4), v["antes"], v["total"], vc[k, 4])
            vc[k, 4] = valor(ws.cell(r, 4).value)
        mes = r2(v["nuevas"] + (v["ajuste"] if a.columna_mes == "variacion" else 0))
        v["mes"] = mes
        ws.cell(r, col).value = mes if mes or v["n_nuevas"] else None
        vc[k, col] = mes
        ws.cell(r, col).number_format = ws.cell(r, 6).number_format
    for c in range(3 if a.ejercicio_nuevo else 4, 19):
        ws.cell(tot, c).value = f"=SUM({L(c)}5:{L(c)}{tot - 1})"
    ws.cell(tot, 19).value = f"=R{tot}-E{tot}"
    for h in wb.worksheets:
        if h.title.strip() == "TABLA RESUMEN OBRAS":
            h["I48"].value = f"=+GETPIVOTDATA(\"Importe\",$A$3)-'{CUADRO}'!E{tot}"

    # descuadre S por obra, calculado aquí (Excel lo recalcula al abrir)
    desc = {}
    for k, r in filas.items():
        s = r2(sum(vc[k, c] for c in range(6, 18)) - vc[k, 4] + vc[k, 3])
        if abs(s) >= 0.01:
            desc[k] = s
    # lo que dirá la celda I48 de TABLA RESUMEN OBRAS: detalle del ejercicio menos (D - C) del cuadro
    i48 = {k: r2((res[k]["det"] if k in res else 0) - (vc[k, 4] - vc[k, 3])) for k in filas}
    i48 = {k: v for k, v in i48.items() if abs(v) >= 0.005}
    avisos += num.avisos

    hoja_cambios(wb, viejo, a, corte, inicio, res, vivas, fuera, noinc, excl, dudas, ajustes, avisos, desc, creadas)
    hoja_control(wb, vivas, tot_cierre, cierre, a, corte, inicio)
    wb.active = 0
    for h in wb.worksheets:
        h.sheet_view.tabSelected = h is wb.worksheets[0]
    # la nota de la cabecera D4 dice de qué corte es la columna
    ws.cell(4, 4).comment = Comment(
        f"Término de POSTV2 actualizado con Sigrid a {corte:%d/%m/%Y}. {MESES[corte.month - 1].capitalize()} = suma de los documentos "
        f"NUEVOS de cada pestaña{'' if a.columna_mes == 'nuevos' else ' más los ajustes'}."
        + (f" Datos: {a.fecha_datos}." if tr else f" Datos de Sigrid cargados el {a.fecha_datos}." if a.fecha_datos else ""), "Control de Costes", width=320, height=120)
    avisos += guarda_al_dia(wb, a.salida)

    sal = dict(archivo=a.salida, corte=f"{corte:%Y-%m-%d}", columna_mes=a.columna_mes,
               total_origen=r2(sum(v["total"] for v in res.values())), detalle_ejercicio=r2(sum(v["det"] for v in res.values())),
               nuevas=dict(lineas=sum(v["n_nuevas"] for v in res.values()), importe=r2(sum(v["nuevas"] for v in res.values())),
                           obras=sum(v["n_nuevas"] > 0 for v in res.values())),
               columna_del_mes=r2(sum(v["mes"] for v in res.values())),
               ajustes=dict(lineas=len(ajustes), importe=r2(sum(x["importe"] for x in ajustes)),
                            detalle=[{q: x[q] for q in ("pest", "codigo", "desc", "importe", "motivo")} for x in ajustes]),
               pestanas_creadas=[v["nom"] for v in res.values() if v["creada"]], filas_creadas_en_cuadro=creadas,
               no_incluidas=[{q: x[q] for q in ("pest", "codigo", "desc", "importe", "motivo")} for x in noinc],
               pendientes_de_decidir=[{q: x[q] for q in ("pest", "codigo", "desc", "importe", "motivo")} for x in dudas],
               excluidas_cierre=dict(lineas=len(excl), importe=r2(sum(x["importe"] for x in excl))),
               obras_negativas=[dict(pest=v["nom"], nuevas=v["nuevas"]) for v in res.values() if v["nuevas"] < 0],
               nuevas_grandes=sorted([dict(pest=v["nom"], codigo=x["codigo"], entidad=x["entidad"], desc=x["desc"], importe=x["importe"])
                                      for v in res.values() for x in v["out"] if x["estado"] == NUEVO and abs(x["importe"]) >= 3000],
                                     key=lambda x: -abs(x["importe"])),
               descuadre_S=desc, comprobacion_I48=dict(total=r2(sum(i48.values())), por_obra=i48), avisos=avisos)
    sal["fuente"] = a.fecha_datos or "datamart de Sigrid"
    if tr:
        sal["cambios_desde_la_carga"] = tr["cambios_desde_la_carga"]
        sal["avisos"] += avisos_tr
    else:
        sal["avisos"].append("Datos del datamart, que se carga de madrugada: lo que se haya tocado hoy en Sigrid no está. "
                             "Con el conector de Sigrid en tiempo real se ponen al día (scripts/tiempo_real.py).")
    escribe_json(a.informe, sal)
    print(json.dumps({q: w for q, w in sal.items() if q not in ("nuevas_grandes",)}, ensure_ascii=False, indent=1))


def ws_merges(p):
    """La plantilla de las pestañas nuevas es la más sencilla: sin notas y con la cabecera estándar."""
    return (p.cab != 6, p.ws.max_row > p.total + 1, p.ws.max_column > 12, p.ws.title)


def en_ejercicio(e, lineas, inicio):
    """¿La factura excluida tiene fecha efectiva dentro del ejercicio (y por eso no está en «hasta»)?"""
    return any(x["codigo"] == e["codigo"] and x["desc"] == e["desc"] and x["importe"] == e["importe"]
               and fecha(x["fecha_ef"]) >= inicio for x in lineas)


def hoja_cambios(wb, viejo, a, corte, inicio, res, vivas, fuera, noinc, excl, dudas, ajustes, avisos, desc, creadas):
    for ws in viejo:
        del wb[ws.title]
    ws = wb.create_sheet(f"CAMBIOS {corte:%d-%m-%Y}", 0)
    neg, gris = Font(bold=True), PatternFill("solid", fgColor="FFD9D9D9")
    r = 1

    def fila(v, fuente=None, relleno=None, fmt=()):
        nonlocal r
        for c, x in enumerate(v, start=1):
            cel = ws.cell(r, c, x)
            if fuente:
                cel.font = fuente
            if relleno:
                cel.fill = relleno
            if isinstance(x, dt.datetime):
                cel.number_format = "dd/mm/yyyy"
            elif c in fmt:
                cel.number_format = "#,##0.00"
        r += 1

    fila([f"POSTV2 · POSTVENTA 2 — Incurrido a origen a {corte:%d/%m/%Y}"], Font(bold=True, size=14))
    fila([(f"Fuente: {a.fecha_datos}. Entran" if a.tiempo_real else f"Fuente: Sigrid (datamart{', carga del ' + a.fecha_datos if a.fecha_datos else ''}). Entran")
          + " los documentos con fecha hasta el "
          f"{corte:%d/%m/%Y}; las facturas que vienen de un albarán toman la fecha del albarán. Incurrido = facturas y abonos + "
          "albaranes pendientes de facturar + partes de trabajo."])
    fila([f"Archivo base: {a.base.replace(chr(92), '/').split('/')[-1]}. ESTADO: NUEVO (verde), FACTURA que sustituye a un albarán (naranja), "
          "MODIFICADO (amarillo). Sin marca = igual que el mes anterior."])
    fila(["Columna del mes en TOTAL INCURRIDO OBRAS = " + ("líneas NUEVO de cada pestaña. Los ajustes de la lista de abajo NO están en esa columna."
          if a.columna_mes == "nuevos" else "líneas NUEVO más los ajustes de la lista de abajo.")])
    r += 1
    fila(["Pestaña", "Obra", "Incurrido origen archivo anterior", "Incurrido origen actualizado", "Diferencia", "Nº líneas nuevas",
          "Importe nuevas", "Ajustes (modificadas, sustituidas con otro importe y bajas)", "Descuadre S en el cuadro"], neg, gris)
    p0 = r
    for k, v in vivas.items():
        rot = str(v["ws"].cell(Pestana(v["ws"]).rot, 1).value).split("·", 1)[-1].strip()
        pt = Pestana(v["ws"])
        fila([v["nom"], rot, v["antes"], f"='{v['ws'].title}'!H{pt.total}", f"=D{r}-C{r}", v["n_nuevas"], v["nuevas"], v["ajuste"],
              desc.get(k, 0)], fmt=(3, 4, 5, 7, 8, 9))
    fila(["TOTAL", None] + [f"=SUM({L(c)}{p0}:{L(c)}{r - 1})" for c in range(3, 10)], neg, gris, (3, 4, 5, 7, 8, 9))

    def lista(titulo, filas, ult="Albarán", campo="albaran"):
        nonlocal r
        r += 2
        fila([titulo], neg)
        if not filas:
            fila(["(ninguna)"])
            return
        fila(["Pestaña", "Fecha", "Código", "Entidad", "Descripción", "Importe", "Motivo", ult], neg, gris)
        i0 = r
        for x in filas:
            fila([x["pest"], x["fecha"], x["codigo"], x["entidad"], x["desc"], x["importe"], x["motivo"], x.get(campo, "")], fmt=(6,))
        fila(["TOTAL", None, None, None, None, f"=SUM(F{i0}:F{r - 1})"], neg, None, (6,))

    if dudas:
        lista("PENDIENTE DE DECIDIR: facturas de albaranes del año anterior que no he podido comprobar (NO están incluidas)", dudas)
    lista("Ajustes del mes: cambios en documentos que ya estaban en el archivo anterior", ajustes, "", "x")
    lista("Líneas del archivo anterior que ya no figuran", fuera, "Sustituido por", "por")
    lista(T_NOINC, noinc)
    lista(T_EXCL, excl)
    r += 2
    fila(["Avisos para revisar"], neg)
    for x in avisos + [f"{res[k]['nom']}: fila nueva en {CUADRO}." for k in creadas] or ["(ninguno)"]:
        fila([f"• {x}"])
    for c, w in zip("ABCDEFGHI", (12, 44, 20, 30, 60, 16, 44, 24, 16)):
        ws.column_dimensions[c].width = w
    for c in range(1, 10):
        ws.cell(p0 - 1, c).alignment = Alignment(wrap_text=True, vertical="top")
    ws.sheet_properties.tabColor = "FFFFC000"
    ws.freeze_panes = None


def hoja_control(wb, vivas, tot_cierre, cierre, a, corte, inicio):
    """Copia oculta de lo generado: el mes que viene dice qué líneas quitó Control de Costes al revisar."""
    ws = wb.create_sheet(CONTROL)
    ws.append(["REGISTRO", "OBRA", "CODIGO", "DESCRIPCION", "IMPORTE", "ESTADO", "FECHA", "ENTIDAD"])
    ws.append(["META", "corte", f"{corte:%Y-%m-%d}", "columna_mes", None, a.columna_mes, "tiempo_real", a.leido_tr])
    for k, v in tot_cierre.items():
        ws.append(["CIERRE", k, None, None, v])
    # documentos computados en el cierre, desde octubre: para reconocer los que se graban o facturan después
    for k, ls in cierre.items():
        for x in ls:
            if x["fecha"] and (fecha(x["fecha"]) >= dt.datetime(inicio.year - 1, 10, 1) or x["codigo"].startswith("AC")):
                ws.append(["CIERRE_LINEA", k, x["codigo"], x["desc"], x["importe"], None, x["fecha"], x["entidad"]])
    for k, v in vivas.items():
        for x in v["out"]:
            ws.append(["LINEA", k, x["codigo"], x["desc"], x["importe"], x["estado"], x["fecha"], x["entidad"]])
    ws.sheet_state = "hidden"


if __name__ == "__main__":
    main()
