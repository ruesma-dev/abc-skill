"""Pone al día con Sigrid en tiempo real las líneas sacadas del datamart.

El datamart se carga de madrugada. Lo que se corrige en Sigrid durante el día (un albarán duplicado que se borra,
un parte que se retoca, una factura que entra) no llega a él hasta la noche. Este script compara el datamart con
Sigrid en tiempo real y deja las líneas como están en Sigrid ahora mismo, con cuatro órdenes que se lanzan seguidas:

  control   da la consulta Q1-TR (totales y huella por partida en Sigrid ahora).
  compara   dice qué partidas han cambiado y da las consultas Q2-TR (identificador, importe y fechas de sus líneas).
  detalle   dice qué líneas son nuevas o han cambiado y da las consultas Q3-TR (esas líneas, enteras).
  mezcla    escribe el fichero de líneas al día y lo comprueba, partida a partida, con Q1-TR.

Cada orden imprime qué hay que lanzar a continuación, con el SQL y los parámetros exactos de `consultar_sigrid`.
Las consultas van de una en una (Sigrid es la base en la que trabaja la empresa) y cada resultado se guarda en un
.json tal como llega, con el nombre que dice el script. El paso 1 del cierre se lanza después con
`--lineas lineas_al_dia.json --control control_tr.json --tiempo-real informe_tr.json`.

Qué se detecta: líneas que aparecen o desaparecen y cambios de importe, de fecha y de unidad (hora, mes, ud).
Qué no: una línea a la que solo le cambian el texto, la cantidad o el precio sin cambiar el importe se queda como
estaba en la carga de la madrugada.
"""
import argparse
import collections
import datetime as dt
import json
import sys

from comun import leer, para, r2

OBRA, CAPITULO = 1659588, 294379          # POSTV2 de Construcciones Ruesma y su capítulo CD
MAX_HUELLA, MAX_DETALLE = 500, 70         # líneas por consulta: el conector recorta las respuestas largas
CADUCA = 120                              # minutos que vale una lectura de Sigrid para seguir trabajando con ella
COLS = ["partida", "origen", "linea_id", "codigo", "fecha_doc", "fecha_ef", "albaran", "entidad", "descripcion",
        "cantidad", "precio", "importe", "unidad", "tipo_hora"]
LETRA = {"F": "FACTURA", "A": "ALBARAN", "P": "PARTE"}
UNIDAD = {"HORA": 1, "DIA": 2, "MES": 3, "UD": 4, "DESCONOCIDA": 5}
M1, M2 = 1000003, 2147483647

# Las mismas reglas que las consultas del datamart (references/consultas.md), escritas para SQL Server:
# - partida de la línea de factura: la suya o, si no lleva, la de su línea de albarán;
# - una factura que viene de un albarán AC de POSTV2 cuenta en la fecha del albarán;
# - albarán: lo pendiente de facturar (importe - cantidad facturada x precio), si no es cero;
# - fechas: la de alta del documento (con.fec) y la de la línea del parte; importes redondeados en decimal.
# `h` es la huella de cada línea: cambia si cambian su importe, sus fechas o su unidad (misma cuenta que huella_linea).
BASE = f"""WITH v AS (SELECT CAST(? AS int) AS ventana, CAST(? AS int) AS inicio, CAST(? AS int) AS corte),
par AS (SELECT ide, RTRIM(LTRIM(cod)) AS cod FROM obrparpar WHERE obride = {OBRA} AND padide = {CAPITULO}),
fl AS (
 SELECT l.ide, l.docide, par.cod AS partida, l.docoritip, l.linoriide, l.res, l.can, l.pre, l.tot FROM dcfpro l JOIN par ON par.ide = l.paride
 UNION ALL
 SELECT l.ide, l.docide, par.cod, l.docoritip, l.linoriide, l.res, l.can, l.pre, l.tot FROM dcapro a JOIN par ON par.ide = a.paride
 JOIN dcfpro l ON l.linoriide = a.ide AND l.docoritip = 14 AND l.paride = 0),
f AS (
 SELECT fl.partida, 'FACTURA' AS origen, fl.ide AS linea_id, c.cod AS codigo, NULLIF(c.fec, 0) AS fdoc,
  NULLIF(CASE WHEN ca.ide IS NOT NULL THEN ca.fec ELSE c.fec END, 0) AS fef, ca.cod AS albaran, pv.res AS entidad, fl.res AS descripcion,
  fl.can AS cantidad, fl.pre AS precio, ROUND(CAST(fl.tot AS decimal(38,10)), 2) AS imp, CAST(NULL AS varchar(12)) AS unidad, CAST(NULL AS varchar(64)) AS tipo_hora, 0 AS u
 FROM fl JOIN con c ON c.ide = fl.docide AND c.tip = 15 JOIN dcf d ON d.ide = fl.docide LEFT JOIN con pv ON pv.ide = NULLIF(d.entide, 0)
 LEFT JOIN dcapro a ON fl.docoritip = 14 AND a.ide = NULLIF(fl.linoriide, 0) AND a.obride = {OBRA}
 LEFT JOIN con ca ON ca.ide = a.docide AND ca.tip = 14 AND ca.cod LIKE 'AC%'
 UNION ALL
 SELECT par.cod, 'ALBARAN', l.ide, c.cod, NULLIF(c.fec, 0), NULLIF(c.fec, 0), NULL, pv.res, l.res, l.can, l.pre,
  ROUND(CAST(l.tot AS decimal(38,10)), 2) - ROUND(CAST(l.canfac AS decimal(38,10)) * CAST(l.pre AS decimal(38,10)), 2), NULL, NULL, 0
 FROM dcapro l JOIN par ON par.ide = l.paride JOIN con c ON c.ide = l.docide AND c.tip = 14 AND c.cod LIKE 'AC%'
 JOIN dca d ON d.ide = l.docide LEFT JOIN con pv ON pv.ide = NULLIF(d.entide, 0)
 WHERE ROUND(CAST(l.tot AS decimal(38,10)), 2) - ROUND(CAST(l.canfac AS decimal(38,10)) * CAST(l.pre AS decimal(38,10)), 2) <> 0 AND ABS(l.tot) < 1e8
 UNION ALL
 SELECT par.cod, 'PARTE', l.ide, c.cod, NULLIF(l.fec, 0), NULLIF(l.fec, 0), NULL, 'CONSTRUCCIONES RUESMA, SA', r.res,
  ROUND(CAST(l.can AS decimal(38,10)), 2), ROUND(CAST(l.pre AS decimal(38,10)), 4), ROUND(CAST(l.tot AS decimal(38,10)), 2),
  CASE h.medide WHEN 1 THEN 'HORA' WHEN 2 THEN 'DIA' WHEN 3 THEN 'MES' WHEN 19 THEN 'UD' ELSE 'DESCONOCIDA' END, h.res,
  CASE h.medide WHEN 1 THEN 1 WHEN 2 THEN 2 WHEN 3 THEN 3 WHEN 19 THEN 4 ELSE 5 END
 FROM hmores l JOIN par ON par.ide = l.paride JOIN con c ON c.ide = l.hmoide LEFT JOIN con r ON r.ide = NULLIF(l.reside, 0)
 LEFT JOIN auxhor h ON h.ide = NULLIF(l.horide, 0)),
g AS (SELECT f.*, CASE WHEN f.fef >= v.ventana OR f.fdoc >= v.ventana THEN 1 ELSE 0 END AS en,
  CASE WHEN f.fef < v.inicio THEN 1 ELSE 0 END AS antes,
  ((CAST(f.linea_id AS bigint) % {M1} + 1) * ((CAST(ROUND(f.imp * 100, 0) AS bigint) + 100000000000) % {M1} + 1)
   + (CAST(f.linea_id AS bigint) % {M1} + 12) * (CAST(f.fef AS bigint) % {M1})
   + (CAST(f.linea_id AS bigint) % {M1} + 24) * (CAST(ISNULL(f.fdoc, 0) AS bigint) % {M1})
   + (CAST(f.linea_id AS bigint) % {M1} + 38) * f.u * 1009) % {M2} AS h
  FROM f JOIN v ON f.fef <= v.corte)
"""
Q1 = """SELECT partida, SUM(en) AS lineas, CAST(SUM(en * imp) AS float) AS importe_lineas, CAST(SUM(antes * imp) AS float) AS origen_anterior,
 CAST(SUM(imp) AS float) AS origen_total, SUM(CASE WHEN origen = 'FACTURA' THEN en ELSE 0 END) AS n_factura,
 SUM(CASE WHEN origen = 'ALBARAN' THEN en ELSE 0 END) AS n_albaran, SUM(CASE WHEN origen = 'PARTE' THEN en ELSE 0 END) AS n_parte,
 SUM(en * h) AS huella FROM g GROUP BY partida ORDER BY partida"""
Q2 = """SELECT LEFT(origen, 1) AS o, linea_id AS i, CAST(imp AS float) AS m, fef AS e, ISNULL(fdoc, 0) AS d, u FROM g
 WHERE en = 1 AND partida = ? AND fef > ? AND fef <= ? AND linea_id > ? AND linea_id <= ? ORDER BY fef, linea_id"""
Q3 = """SELECT partida, origen, linea_id, RTRIM(codigo) AS codigo, STUFF(STUFF(CAST(fdoc AS char(8)), 5, 0, '-'), 8, 0, '-') AS fecha_doc,
 STUFF(STUFF(CAST(fef AS char(8)), 5, 0, '-'), 8, 0, '-') AS fecha_ef, RTRIM(albaran) AS albaran, entidad, descripcion,
 CAST(ROUND(CAST(cantidad AS decimal(38,10)), 6) AS float) AS cantidad, CAST(ROUND(CAST(precio AS decimal(38,10)), 6) AS float) AS precio,
 CAST(imp AS float) AS importe, unidad, tipo_hora
 FROM g WHERE en = 1 AND ({donde}) ORDER BY partida, fef, codigo, linea_id"""
NADA = (0, 0.0, 0, 0, 0, 0)


def sql(cola):
    return " ".join((BASE + cola).split())


def crudo(path):
    try:
        d = json.load(open(path, encoding="utf-8"))
    except (OSError, ValueError) as e:
        para(f"no puedo leer {path} ({e}). Guarda el resultado de la consulta tal como llega.")
    if isinstance(d, list) and d and isinstance(d[0], dict) and "text" in d[0]:      # guardado como bloques de texto
        d = json.loads("".join(b.get("text", "") for b in d))
    if isinstance(d, dict) and isinstance(d.get("result"), str):
        d = json.loads(d["result"])
    if not isinstance(d, dict) or "columnas" not in d or "filas" not in d:
        para(f"{path} no es el resultado de una consulta (faltan «columnas» y «filas»).")
    return d


def filas(path, que, si_recortada):
    d = crudo(path)
    if d.get("truncado"):
        para(f"la consulta {path} ({que}) llegó recortada: trae {len(d['filas'])} líneas y faltan más. {si_recortada}")
    return [dict(zip(d["columnas"], f)) for f in d["filas"]], d


def entero(f):
    if f in (None, "", 0):
        return 0
    s = str(f)[:10].replace("-", "")
    if not (s.isdigit() and len(s) == 8):
        para(f"no entiendo la fecha «{f}»: tiene que ser AAAA-MM-DD.")
    return int(s)


def fecha(n):
    s = str(n)
    return f"{s[:4]}-{s[4:6]}-{s[6:]}"


def clave(x):
    return ("FACTURA" if x["origen"] == "ABONO" else x["origen"]), int(x["linea_id"])


def cod_unidad(x):
    return 0 if clave(x)[0] != "PARTE" else UNIDAD.get(x.get("unidad"), 5)


def huella_linea(i, importe, fef, fdoc, u):
    """La misma cuenta que la columna h del SQL."""
    a = int(i) % M1
    c = (int(round(r2(importe) * 100)) + 100000000000) % M1
    return ((a + 1) * (c + 1) + (a + 12) * (fef % M1) + (a + 24) * (fdoc % M1) + (a + 38) * u * 1009) % M2


def valores(x):
    """(importe, fecha efectiva, fecha del documento, unidad) de una línea entera."""
    return r2(x["importe"]), entero(x["fecha_ef"]), entero(x["fecha_doc"]), cod_unidad(x)


def huella(ls):
    """Lo mismo que calcula Q1-TR por partida. ls: {(origen, id): (importe, fef, fdoc, unidad)}"""
    c = collections.Counter(q[0] for q in ls)
    return (len(ls), r2(sum(v[0] for v in ls.values())), c["FACTURA"], c["ALBARAN"], c["PARTE"],
            sum(huella_linea(q[1], *v) for q, v in ls.items()))


def del_control(c):
    return (int(c["lineas"]), r2(c["importe_lineas"]), int(c["n_factura"]), int(c["n_albaran"]), int(c["n_parte"]), int(c["huella"] or 0))


def datamart(paths):
    """{partida: {(origen, id): línea}} de las líneas del datamart."""
    por = collections.defaultdict(dict)
    vistos = set()
    for p in paths:
        for x in leer(p):
            if clave(x) in vistos:
                para(f"la línea {clave(x)} aparece dos veces: los tramos de la consulta del datamart se solapan.")
            vistos.add(clave(x))
            por[str(x["partida"]).strip()][clave(x)] = x
    return por


def control(path):
    ls, d = filas(path, "Q1-TR", "No debería pasar con una fila por partida: repite la consulta con max_filas 1000.")
    if "huella" not in d["columnas"]:
        para(f"{path} no es el control de tiempo real (Q1-TR): le falta la columna «huella».")
    if not d.get("leido"):
        para(f"{path} no dice a qué hora se leyó Sigrid: guarda el resultado de consultar_sigrid tal como llega.")
    return {str(c["partida"]).strip(): c for c in ls}, d["leido"]


def minutos(leido, hasta=None):
    t = dt.datetime.fromisoformat(leido)
    return ((hasta and dt.datetime.fromisoformat(hasta)) or dt.datetime.now(dt.timezone.utc)) - t


def vigente(a, leido, que="el control de tiempo real"):
    m = minutos(leido).total_seconds() / 60
    if not -5 <= m <= a.caduca:
        para(f"{que} se leyó el {hora(leido)}, hace {m:.0f} minutos: ya no vale como «ahora». Empieza de nuevo por la orden «control».")


def hora(leido):
    """'2026-12-21T22:48:17+00:00' -> '21/12/2026 23:48', hora de Madrid."""
    t = dt.datetime.fromisoformat(leido).astimezone(dt.timezone.utc).replace(tzinfo=None)

    def ultimo_domingo(a, m):
        d = dt.datetime(a, m, 31, 1)
        return d - dt.timedelta(days=(d.weekday() + 1) % 7)
    verano = ultimo_domingo(t.year, 3) <= t < ultimo_domingo(t.year, 10)
    return f"{t + dt.timedelta(hours=2 if verano else 1):%d/%m/%Y %H:%M}"


def cambiadas(dm, tr):
    return sorted(k for k in set(dm) | set(tr)
                  if huella({q: valores(x) for q, x in dm.get(k, {}).items()}) != (del_control(tr[k]) if k in tr else NADA))


def plan_de(a):
    try:
        return json.load(open(a.plan, encoding="utf-8"))
    except FileNotFoundError:
        para(f"no encuentro {a.plan}: lanza antes la orden «control».")


def guarda(a, plan, **salida):
    json.dump(plan, open(a.plan, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print(json.dumps(salida, ensure_ascii=False, indent=1))


def lanza(consultas):
    return [dict(guardar_como=c["fichero"], sql=c["sql"], parametros=c["parametros"], max_filas=1000) for c in consultas]


def por_nombre(paths, cons, que):
    """Empareja los ficheros con las consultas del plan por su nombre, vengan en el orden que vengan."""
    dados = {p.replace("\\", "/").rsplit("/", 1)[-1]: p for p in paths}
    falta = [c["fichero"] for c in cons if c["fichero"] not in dados]
    sobra = sorted(set(dados) - {c["fichero"] for c in cons})
    if falta or sobra:
        para(f"los ficheros de {que} no son los del plan" + (f"; faltan {', '.join(falta)}" if falta else "")
             + (f"; sobran {', '.join(sobra)}" if sobra else "") + ". Guarda cada resultado con el nombre que dio el script.")
    return [(dados[c["fichero"]], c) for c in cons]


def de_esta_pasada(path, d, plan):
    m = minutos(plan["leido"], d.get("leido") or "1970-01-01T00:00:00+00:00").total_seconds() / 60
    if not d.get("leido") or not -1 <= m <= CADUCA:
        para(f"{path} no es de esta pasada (se leyó el {hora(d['leido']) if d.get('leido') else '?'}, y el control, el {hora(plan['leido'])}). "
             "Lanza las consultas que dio el script y guarda cada resultado tal como llega.")


# ------------------------------------------------------------------ órdenes

def o_control(a):
    corte = entero(a.corte)
    inicio = entero(a.inicio or f"{str(corte)[:4]}-01-01")
    ventana = entero(a.ventana) if a.ventana else inicio
    if not ventana <= inicio <= corte:
        para("las fechas no son coherentes: tiene que ser ventana <= inicio <= corte.")
    plan = dict(corte=corte, inicio=inicio, ventana=ventana, base=[ventana, inicio, corte])
    guarda(a, plan, que_hacer="Llama a contexto_sigrid() si no lo has hecho en esta conversación. Lanza esta consulta con "
           "consultar_sigrid y guarda el resultado, tal como llega, en control_tr.json. Después: orden «compara».",
           consulta=dict(guardar_como="control_tr.json", sql=sql(Q1), parametros=plan["base"], max_filas=1000))


def cuadra_datamart(dm, path, plan):
    """Las líneas del datamart contra su propio control (Q1): que no falte un tramo ni sean de otra ventana."""
    ctr = {str(c["partida"]).strip(): c for c in leer(path)}
    for k in sorted(set(dm) | set(ctr)):
        n, s = len(dm.get(k, {})), r2(sum(r2(x["importe"]) for x in dm.get(k, {}).values()))
        c = ctr.get(k, dict(lineas=0, importe_lineas=0))
        if n != int(c["lineas"]) or abs(s - float(c["importe_lineas"])) > 0.02:
            para(f"partida {k}: las líneas del datamart son {n} y suman {s:.2f} €, y su control (Q1) dice {c['lineas']} y "
                 f"{float(c['importe_lineas']):.2f} €. Falta o sobra un tramo de Q3, o el control es de otra consulta.")
    for ls in dm.values():
        for x in ls.values():
            e, d = entero(x["fecha_ef"]), entero(x["fecha_doc"])
            if e > plan["corte"]:
                para(f"las líneas del datamart pasan del corte {fecha(plan['corte'])} ({x['codigo']}): no son de este cierre.")
            if e < plan["ventana"] and d < plan["ventana"]:
                para(f"las líneas del datamart empiezan antes que el control de tiempo real ({x['codigo']}, {x['fecha_ef']}; "
                     f"el control empieza el {fecha(plan['ventana'])}). Repite la orden «control» con la misma --ventana que usaste en Q1 y Q3.")


def trocea(ls, n, mx, plan):
    """[(fecha desde, fecha hasta, id desde, id hasta)] para que ninguna consulta pase de mx líneas."""
    partes = -(-max(n, len(ls), 1) // mx)
    tope = 2147483647
    if partes == 1:
        return [(0, plan["corte"], 0, tope)]
    if not ls:                                       # partida que el datamart no tiene: se reparte el periodo a partes iguales
        d0, d1 = (dt.datetime.strptime(str(x), "%Y%m%d") for x in (plan["ventana"], plan["corte"]))
        cortes = sorted({int((d0 + (d1 - d0) * i / partes).strftime("%Y%m%d")) for i in range(1, partes)})
        cortes = [c for c in cortes if c < plan["corte"]]
        return [(a, b, 0, tope) for a, b in zip([0] + cortes, cortes + [plan["corte"]])]
    orden = sorted((entero(x["fecha_ef"]), q[1]) for q, x in ls.items())
    out, desde = [], 0
    dias = collections.Counter(f for f, _ in orden)
    acum, cortes = 0, []
    for f in sorted(dias):
        if acum and acum + dias[f] > mx:
            cortes.append(ant)
            acum = 0
        acum += dias[f]
        ant = f
    for a, b in zip([0] + cortes, cortes + [plan["corte"]]):
        ids = sorted(i for f, i in orden if a < f <= b)
        if len(ids) > mx:                            # muchas líneas el mismo día: se parte por identificador
            ks = [ids[len(ids) * j // -(-len(ids) // mx)] for j in range(1, -(-len(ids) // mx))]
            out += [(a, b, x, y) for x, y in zip([0] + ks, ks + [tope])]
        else:
            out.append((a, b, 0, tope))
    return out


def o_compara(a):
    plan = plan_de(a)
    dm, (tr, leido) = datamart(a.lineas), control(a.control_tr)
    vigente(a, leido)
    cuadra_datamart(dm, a.control_dm, plan)
    cam, cons = cambiadas(dm, tr), []
    for k in cam:
        for desde, hasta, i0, i1 in trocea(dm.get(k, {}), int(tr[k]["lineas"]) if k in tr else 0, a.max, plan):
            cons.append(dict(fichero=f"huella_{len(cons) + 1}.json", partida=k, desde=desde, hasta=hasta, id_desde=i0, id_hasta=i1,
                             sql=sql(Q2), parametros=plan["base"] + [k, desde, hasta, i0, i1]))
    plan.update(leido=leido, cambiadas=cam, huellas=cons, detalle=None)
    resumen = [dict(partida=k, datamart=huella({q: valores(x) for q, x in dm.get(k, {}).items()})[:2],
                    sigrid_ahora=del_control(tr[k])[:2] if k in tr else (0, 0.0)) for k in cam]
    guarda(a, plan, sigrid_leido=hora(leido), partidas_cambiadas=resumen,
           que_hacer=("Lanza estas consultas con consultar_sigrid, de una en una, y guarda cada resultado tal como llega, con su nombre. "
                      "Después: orden «detalle»." if cons else
                      "El datamart coincide con Sigrid en todas las partidas. Lanza la orden «mezcla» sin --huellas ni --detalle."),
           consultas=lanza(cons))


def lee_huellas(a, plan, tr):
    """{partida: {(origen, id): (importe, fef, fdoc, unidad)}} de las consultas Q2-TR, comprobadas contra el control."""
    ahora = collections.defaultdict(dict)
    for p, c in por_nombre(a.huellas, plan["huellas"], "Q2-TR (--huellas)"):
        ls, d = filas(p, "Q2-TR", "Lanza de nuevo «compara» con --max a la mitad y repite sus consultas. Si con --max 50 sigue recortada, "
                       "hoy no se puede poner al día esa partida: sigue con las líneas del datamart y dilo al entregar.")
        if d["columnas"] != ["o", "i", "m", "e", "d", "u"]:
            para(f"{p} no es una consulta Q2-TR.")
        de_esta_pasada(p, d, plan)
        for x in ls:
            if not (c["desde"] < x["e"] <= c["hasta"] and c["id_desde"] < x["i"] <= c["id_hasta"]):
                para(f"{p} no es el resultado de su consulta del plan (partida {c['partida']}): lánzala con los parámetros que dio el script.")
            q = (LETRA[x["o"]], int(x["i"]))
            if q in ahora[c["partida"]]:
                para(f"la línea {q} aparece dos veces en las consultas Q2-TR.")
            ahora[c["partida"]][q] = (r2(x["m"]), int(x["e"]), int(x["d"]), int(x["u"]))
    esperado = {k: del_control(tr[k]) if k in tr else NADA for k in set(plan["cambiadas"]) | set(tr)}
    tengo = {k: huella(ahora.get(k, {})) for k in plan["cambiadas"]}
    for k, h in tengo.items():
        otra = next((kk for kk, c in esperado.items() if kk != k and h == c and h != NADA and h != esperado[k]), None)
        if otra:
            para(f"lo guardado como resultado de la partida {k} es de la partida {otra}: los ficheros de Q2-TR tienen los nombres cambiados. "
                 "Guarda cada resultado con el nombre que dio el script para su consulta.")
    for k, h in tengo.items():
        c = esperado[k]
        if h != c:
            para(f"partida {k}: las consultas Q2-TR dan {h[0]} líneas y {h[1]:.2f} €, y el control Q1-TR, {c[0]} y {c[1]:.2f} €. "
                 "Sigrid ha cambiado entre una consulta y otra, o falta el resultado de alguna: empieza de nuevo por «control».")
    return ahora


def diferencias(dm, ahora, cam):
    """Líneas que hay que traer enteras (nuevas o modificadas) y líneas que ya no están en su partida."""
    traer, fuera = [], []
    for k in cam:
        antes = dm.get(k, {})
        traer += [(k, q) for q, v in ahora.get(k, {}).items() if q not in antes or valores(antes[q]) != v]
        fuera += [(k, q) for q in antes if q not in ahora.get(k, {})]
    return traer, fuera


def o_detalle(a):
    plan = plan_de(a)
    dm, (tr, leido) = datamart(a.lineas), control(a.control_tr)
    if plan.get("leido") != leido:
        para("el plan se hizo con otro control de tiempo real: repite la orden «compara».")
    vigente(a, leido)
    traer, _ = diferencias(dm, lee_huellas(a, plan, tr), plan["cambiadas"])
    cons = []
    for i in range(0, len(traer), a.max):
        grupo = collections.defaultdict(list)
        for _, (o, n) in traer[i:i + a.max]:
            grupo[o].append(n)
        donde = " OR ".join(f"(origen = '{o}' AND linea_id IN ({', '.join('?' * len(ns))}))" for o, ns in sorted(grupo.items()))
        cons.append(dict(fichero=f"detalle_{len(cons) + 1}.json", sql=sql(Q3.format(donde=donde)),
                         parametros=plan["base"] + [n for _, ns in sorted(grupo.items()) for n in ns], lineas=len(traer[i:i + a.max])))
    plan["detalle"] = cons
    guarda(a, plan, lineas_nuevas_o_modificadas=len(traer),
           que_hacer=("Lanza estas consultas con consultar_sigrid, de una en una, y guarda cada resultado tal como llega, con su nombre. "
                      "Después: orden «mezcla»." if cons else
                      "No hay líneas nuevas ni modificadas, solo líneas que ya no están. Lanza la orden «mezcla» con --huellas y sin --detalle."),
           consultas=lanza(cons))


def o_mezcla(a):
    plan = plan_de(a)
    dm, (tr, leido) = datamart(a.lineas), control(a.control_tr)
    if plan.get("leido") != leido:
        para("el plan se hizo con otro control de tiempo real: repite la orden «compara».")
    vigente(a, leido)
    cam = cambiadas(dm, tr)
    if cam != plan.get("cambiadas"):
        para("las partidas que han cambiado no son las del plan: repite la orden «compara» con estas mismas líneas.")
    ahora = lee_huellas(a, plan, tr) if cam else {}
    traer, fuera = diferencias(dm, ahora, cam)
    if traer and plan.get("detalle") is None:
        para("falta la orden «detalle»: hay líneas nuevas o modificadas en Sigrid.")
    enteras = {}
    for p, _ in por_nombre(a.detalle, plan.get("detalle") or [], "Q3-TR (--detalle)"):
        ls, d = filas(p, "Q3-TR", "Lanza de nuevo «detalle» con --max a la mitad y repite sus consultas.")
        de_esta_pasada(p, d, plan)
        for x in ls:
            enteras[clave(x)] = {c: x.get(c) for c in COLS}
    donde = {q: k for k in cam for q in ahora.get(k, {})}                 # dónde está ahora cada línea de las partidas cambiadas
    final, cambios = [], []

    def anota(k, q, x, que, antes, ahora_):
        cambios.append(dict(partida=k, origen=q[0], linea_id=q[1], codigo=str(x["codigo"]).strip(), entidad=(x["entidad"] or "").strip(),
                            descripcion=(x["descripcion"] or "").strip(), que=que, datamart=antes, sigrid_ahora=ahora_))
    for k in sorted(set(dm) | set(tr)):
        if k not in cam:
            final += list(dm.get(k, {}).values())
            continue
        antes = dm.get(k, {})
        for q, v in sorted(ahora.get(k, {}).items(), key=lambda t: (t[1][1], t[0][1])):
            if (k, q) not in traer:
                final.append(antes[q])
                continue
            x = enteras.get(q)
            if not x or str(x["partida"]).strip() != k or valores(x) != v:
                para(f"la línea {q} de la partida {k} no viene en las consultas Q3-TR, o viene distinta: Sigrid ha cambiado entre una "
                     "consulta y otra. Empieza de nuevo por la orden «control».")
            final.append(x)
            y = antes.get(q)
            viene = next((kk for kk, qq in fuera if qq == q and kk != k), None)
            if y:
                cuales = [n for n, p, s in zip(("importe", "fecha", "fecha del documento", "unidad"), valores(y), v) if p != s]
                anota(k, q, x, "modificada: " + ", ".join(cuales), r2(y["importe"]), v[0])
            elif viene:
                anota(k, q, x, f"viene de la partida {viene}", r2(dm[viene][q]["importe"]), v[0])
            else:
                anota(k, q, x, "nueva en Sigrid" + (f" (factura del albarán {x['albaran']})" if x.get("albaran") else ""), None, v[0])
        for kk, q in fuera:
            if kk != k or q in donde:                       # las que han pasado a otra partida ya están anotadas allí
                continue
            y = antes[q]
            fras = sorted({str(x["codigo"]).strip() for x in enteras.values() if x.get("albaran") and q[0] == "ALBARAN"
                           and str(x["albaran"]).strip() == str(y["codigo"]).strip()})
            anota(k, q, y, f"albarán ya facturado ({', '.join(fras)})" if fras else
                  "ya no figura en POSTV2 a esa fecha (borrada, anulada, facturada o llevada a otra obra)", r2(y["importe"]), None)
    por = collections.defaultdict(dict)
    for x in final:
        por[str(x["partida"]).strip()][clave(x)] = valores(x)
    if sum(len(v) for v in por.values()) != len(final):
        para("hay líneas repetidas en el resultado. No entregues nada: repite desde «control».")
    for k in sorted(set(por) | set(tr)):                      # la comprobación que manda: todo, contra Q1-TR
        h, c = huella(por.get(k, {})), del_control(tr[k]) if k in tr else NADA
        if h != c:
            para(f"partida {k}: quedan {h[0]} líneas y {h[1]:.2f} €, y Sigrid en tiempo real dice {c[0]} y {c[1]:.2f} € "
                 "(o cambia la fecha o la unidad de alguna). No entregues nada: repite desde «control».")
    json.dump(dict(columnas=COLS, filas=[[x.get(c) for c in COLS] for x in final], truncado=False, leido=leido,
                   fuente="datamart puesto al día con Sigrid en tiempo real"), open(a.salida, "w", encoding="utf-8"), ensure_ascii=False)
    total_dm = r2(sum(r2(x["importe"]) for ls in dm.values() for x in ls.values()))
    total = r2(sum(r2(x["importe"]) for x in final))
    rep = dict(archivo=a.salida, control=a.control_tr, leido=leido, sigrid_leido=hora(leido), fecha_datos=f"Sigrid en tiempo real, {hora(leido)}",
               lineas=len(final), importe=total, importe_datamart=total_dm, efecto_en_el_incurrido=r2(total - total_dm),
               partidas_puestas_al_dia=cam, cambios_desde_la_carga=cambios,
               no_se_detecta="Cambios de texto, cantidad o precio de una línea que conserva su importe: quedan como en la carga.",
               que_hacer=f"Lanza el paso 1 con --lineas {a.salida} --control {a.control_tr} --tiempo-real {a.informe}. "
               "Al entregar, cuenta uno a uno los cambios desde la carga.")
    json.dump(rep, open(a.informe, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print(json.dumps(rep, ensure_ascii=False, indent=1))


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="orden", required=True)
    p = sub.add_parser("control")
    p.add_argument("--corte", required=True, help="AAAA-MM-DD")
    p.add_argument("--inicio", help="primer día del ejercicio; por defecto, el 1 de enero del año del corte")
    p.add_argument("--ventana", help="solo en el primer cierre del año: el 1 de enero del año anterior (la misma {VENTANA} de Q1 y Q3)")
    for n, mx in (("compara", MAX_HUELLA), ("detalle", MAX_DETALLE), ("mezcla", 0)):
        p = sub.add_parser(n)
        p.add_argument("--lineas", nargs="+", required=True, help="líneas del datamart (Q3)")
        p.add_argument("--control-tr", required=True, help="resultado de Q1-TR")
        p.add_argument("--caduca", type=int, default=CADUCA, help=argparse.SUPPRESS)
        if n == "compara":
            p.add_argument("--control-dm", required=True, help="control del datamart (Q1), el de esas mismas líneas")
        else:
            p.add_argument("--huellas", nargs="*", default=[], help="resultados de Q2-TR")
        if n != "mezcla":
            p.add_argument("--max", type=int, default=mx, help="líneas por consulta")
    p.add_argument("--detalle", nargs="*", default=[], help="resultados de Q3-TR")
    p.add_argument("--salida", default="lineas_al_dia.json")
    p.add_argument("--informe", default="informe_tr.json")
    for p in sub.choices.values():
        p.add_argument("--plan", default="plan_tr.json")
    a = ap.parse_args()
    {"control": o_control, "compara": o_compara, "detalle": o_detalle, "mezcla": o_mezcla}[a.orden](a)


if __name__ == "__main__":
    sys.exit(main())
