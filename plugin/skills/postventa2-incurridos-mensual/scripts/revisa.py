"""Revisión independiente de los archivos de incurridos de Postventa.

No usa el código de los pasos 1-3: vuelve a leer los archivos y los datos de Sigrid por su cuenta.

  python revisa.py --corte 2026-11-30 --lineas l1.json l2.json ... --detalle <detalle>.xlsx [--revisado] \
      [--parcial <parcial>.xlsx] [--postventa <archivo de Ana Belén>.xlsx] [--informe revision.json]

Termina con código 1 si hay algún FALLO. Los AVISOS no impiden entregar, pero hay que mirarlos y contarlos.
"""
import argparse
import collections
import datetime as dt
import json
import posixpath
import re
import sys
import zipfile

import openpyxl
from lxml import etree

S = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
RI = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
fallos, avisos, bien = [], [], []


def ok(cond, txt, detalle=None):
    (bien if cond else fallos).append(txt if cond or detalle is None else f"{txt}: {detalle}")
    return cond


def clave(c):
    return re.sub(r"[\s_-]", "", str(c)).upper().lstrip("0")


def num(v):
    if v in (None, ""):
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    t = str(v).lstrip("=").replace(" ", "")
    if not re.fullmatch(r"[-+*/().\d]+", t):
        raise ValueError(v)
    return float(eval(t, {"__builtins__": {}}))


def cnum(cel, guardado):
    """Número de una celda; si la fórmula lleva referencias, el valor que guardó Excel."""
    try:
        return num(cel.value)
    except ValueError:
        v = guardado()[cel.parent.title][cel.coordinate].value
        if isinstance(v, (int, float)):
            return float(v)
        avisos.append(f"{cel.parent.title}!{cel.coordinate}: no he podido leer {cel.value}; guarda el archivo en Excel y repite.")
        return 0.0


def datos(paths):
    out = []
    for p in paths:
        d = json.load(open(p, encoding="utf-8"))
        if "result" in d:
            d = json.loads(d["result"])
        ok(not d.get("truncado"), f"consulta {posixpath.basename(p)} completa")
        out += [dict(zip(d["columnas"], f)) for f in d["filas"]]
    return out


def lee_hojas(path):
    """{clave: (título, [líneas], hasta, formula_total)} de las pestañas xxxxPV."""
    wb = openpyxl.load_workbook(path)
    hojas = {}
    for ws in wb.worksheets:
        if not re.fullmatch(r"\d+\w*-?PV", ws.title):
            continue
        filas = list(ws.iter_rows(min_row=1, max_col=12, values_only=True))
        c = next(i for i, f in enumerate(filas) if f[1] == "Fecha")
        k = clave(str(filas[c + 1][0]).split("·")[0])
        lin, hasta, pie = [], 0.0, None
        for i, f in enumerate(filas[c + 2:], start=c + 3):
            a = str(f[0] or "").upper()
            if "ORIGEN HASTA" in a:
                hasta = num(f[7])
            elif "TOTAL P" in a:
                pie = f[7]
                break
            elif f[2]:
                lin.append((str(f[2]), str(f[4] or ""), round(num(f[7]), 2), f[9] or "", f[8], f[1], f[3], f[10]
                            if len(f) > 10 else "", f[5], f[6]))
        suma = filas[c + 1][7]
        m = re.fullmatch(r"=SUM\(H(\d+):H(\d+)\)", str(suma or ""))
        ok(bool(m) and int(m[1]) == c + 3 and int(m[2]) >= c + 2 + len(lin), f"{ws.title}: el total de la pestaña suma todas sus líneas", suma)
        hojas[k] = (ws.title, lin, hasta, pie)
    return wb, hojas


# en lee_hojas: 0 código, 1 descripción, 2 importe, 3 obra, 4 tipo, 5 fecha, 6 entidad, 7 estado, 8 cantidad, 9 precio

def revisa_detalle(path, sig, corte, revisado, inicio):
    wb, H = lee_hojas(path)
    # documentos del ejercicio anterior (solo vienen en el primer cierre del año): o están como línea, o van en «hasta»
    viejas = [x for x in sig if max(str(x["fecha_doc"]), str(x["fecha_ef"]))[:10] < inicio]
    if viejas:
        tiene = collections.Counter((k, a[0], a[2]) for k, v in H.items() for a in v[1])
        ids, imp = set(), 0.0
        for x in viejas:
            q = (clave(x["partida"]), str(x["codigo"]).strip(), round(float(x["importe"]), 2))
            if tiene[q] > 0:
                tiene[q] -= 1
            else:
                ids.add(id(x))
                imp += float(x["importe"])
        sig = [x for x in sig if id(x) not in ids]
        avisos.append(f"{len(ids)} líneas del ejercicio anterior ({imp:.2f} €) se dan por computadas en el cierre; "
                      f"{len(viejas) - len(ids)} entran ahora.")
    cache = {}

    def guardado():
        if not cache:
            cache[0] = openpyxl.load_workbook(path, data_only=True)
        return cache[0]
    por = collections.defaultdict(list)
    for x in sig:
        por[clave(x["partida"])].append(x)
    tit = {k: v[0] for k, v in H.items()}
    por_tit = {v: k for k, v in tit.items()}
    # lo que el propio archivo declara fuera
    fuera = collections.defaultdict(collections.Counter)
    cam = next((w for w in wb.worksheets if w.title.startswith("CAMBIOS")), None)
    if ok(cam is not None, "el detalle lleva la hoja CAMBIOS"):
        act = False
        for f in cam.iter_rows(max_col=8, values_only=True):
            t = str(f[0] or "")
            if t.startswith(("Líneas de Sigrid que NO", "Facturas excluidas", "PENDIENTE DE DECIDIR")):
                act = t.startswith("PENDIENTE") and "dudas" or "fuera"
            elif act and not t:
                act = False
            elif act and t not in ("Pestaña", "TOTAL", "(ninguna)"):
                fuera[por_tit.get(t) or clave(re.sub(r"-?PV$", "", t))][(str(f[2]), str(f[4] or ""), round(num(f[5]), 2))] += 1
                if act == "dudas":
                    avisos.append(f"{t}: {f[2]} ({f[5]} €) está sin decidir y no se ha incluido.")
    tot_s = tot_h = tocado = exc = 0.0
    for k in sorted(set(H) | set(por)):
        s = collections.Counter((str(x["codigo"]).strip(), (x["descripcion"] or "").strip(), round(float(x["importe"]), 2)) for x in por.get(k, []))
        h = collections.Counter((a[0], a[1].strip(), a[2]) for a in (H[k][1] if k in H else []))
        dec = (s - h) & fuera.get(k, collections.Counter())      # declaradas fuera que Sigrid sigue teniendo
        exc += sum(q[2] * n for q, n in dec.items())
        falta = s - h - dec
        sobra = h - s
        # misma línea con la descripción retocada a mano: se compara por código e importe
        f2 = collections.Counter((c, i) for (c, d, i), n in falta.items() for _ in range(n))
        s2 = collections.Counter((c, i) for (c, d, i), n in sobra.items() for _ in range(n))
        com = f2 & s2
        f2, s2 = f2 - com, s2 - com
        if revisado:
            avisos.extend(f"{tit.get(k, k)}: Control de Costes ha quitado {c} ({i:.2f} €)." for c, i in f2.elements())
            avisos.extend(f"{tit.get(k, k)}: {c} ({i:.2f} €) no sale así de Sigrid: puesta o cambiada a mano." for c, i in s2.elements())
            tocado += sum(i for _, i in s2.elements()) - sum(i for _, i in f2.elements())
        else:
            ok(not f2, f"obra {k}: no falta ninguna línea de Sigrid", dict(list(f2.items())[:5]))
            ok(not s2, f"obra {k}: no sobra ninguna línea", dict(list(s2.items())[:5]))
        tot_s += sum(float(x["importe"]) for x in por.get(k, []))
        tot_h += sum(a[2] for a in (H[k][1] if k in H else []))
    ok(abs(tot_s - exc + tocado - tot_h) < 0.02, "el detalle suma lo de Sigrid menos lo declarado fuera", f"{tot_s:.2f} - {exc:.2f} frente a {tot_h:.2f}")
    # TOTAL y su tabla
    t = [f for f in wb["TOTAL"].iter_rows(min_row=2, max_col=10, values_only=True) if f[1]]
    igual = collections.Counter((str(f[1]), str(f[3] or ""), round(num(f[6]), 2)) for f in t) \
        == collections.Counter((a[0], a[1], a[2]) for v in H.values() for a in v[1])
    if revisado and not igual:
        avisos.append("La hoja TOTAL del detalle no tiene las mismas líneas que las pestañas: se cambió algo en una y no en la otra.")
    else:
        ok(igual, "la hoja TOTAL tiene las mismas líneas que las pestañas")
    for q in wb["TOTAL"].tables.values():
        ok(q.ref == f"A1:I{len(t) + 1}", f"{q.name} abarca todas las filas de TOTAL", f"{q.ref}, {len(t)} líneas")
    # cuadro
    ws = wb["TOTAL INCURRIDO OBRAS"]
    col = next((c for c in range(6, 18) if isinstance(ws.cell(4, c).value, dt.datetime) and
                (ws.cell(4, c).value.year, ws.cell(4, c).value.month) == (corte.year, corte.month)), None)
    ok(col is not None, "el cuadro tiene la columna del mes")
    fil = {clave(ws.cell(r, 1).value): r for r in range(5, ws.max_row + 1) if ws.cell(r, 1).value is not None}
    ctrl = next((f for f in wb["CONTROL"].iter_rows(values_only=True) if f[0] == "META"), None) if "CONTROL" in wb.sheetnames else None
    modo = ctrl[5] if ctrl else "nuevos"
    for k, (n, lin, hasta, _) in H.items():
        if k not in fil:
            ok(not lin, f"{n} tiene fila en el cuadro")
            continue
        r = fil[k]
        nv = round(sum(a[2] for a in lin if a[7] == "NUEVO"), 2)
        mes = round(cnum(ws.cell(r, col), guardado), 2) if col else 0
        if abs(mes - nv) >= 0.01:
            (fallos if modo == "nuevos" else avisos).append(
                f"{n}: la columna del mes dice {mes:.2f} € y las líneas NUEVO suman {nv:.2f} €.")
        total = round(sum(a[2] for a in lin) + hasta, 2)
        D, C = cnum(ws.cell(r, 4), guardado), cnum(ws.cell(r, 3), guardado)
        otros = round(C - hasta, 2)          # lo que el cuadro lleva de otras obras antiguas
        if abs(D - total - otros) >= 1 and abs(D - total) >= 1 and lin:
            avisos.append(f"{n}: la columna D ({D:.2f} €) no es el total de la pestaña ({total:.2f} €) más lo que ya había ({otros:.2f} €).")
        desc = round(sum(cnum(ws.cell(r, c), guardado) for c in range(6, 18)) - D + C, 2)
        if abs(desc) >= 1:
            avisos.append(f"{n}: el cuadro descuadra {desc:+.2f} € en la columna S (documentos de meses anteriores que han cambiado).")
    return H, wb


def revisa_parcial(path, H):
    wb, P = lee_hojas(path)
    nuevo = {k: [a for a in v[1] if a[7] == "NUEVO"] for k, v in H.items()}
    nuevo = {k: v for k, v in nuevo.items() if v}
    solo_aj = {k for k, v in P.items() if v[1] and all(x[7] == "AJUSTE" for x in v[1])}
    ok(set(P) - solo_aj == set(nuevo), "el parcial tiene justo las obras con líneas nuevas", sorted((set(P) - solo_aj) ^ set(nuevo)))
    aj = 0
    for k, (n, lin, _, _) in P.items():
        a = collections.Counter(x[:3] for x in lin if x[7] != "AJUSTE")
        aj += sum(x[7] == "AJUSTE" for x in lin)
        ok(a == collections.Counter(x[:3] for x in nuevo.get(k, [])), f"parcial {n}: mismas líneas que las NUEVO del detalle")
    if aj:
        avisos.append(f"El parcial lleva {aj} líneas de AJUSTE (modo «variación»).")
    t = [f for f in wb["TOTAL"].iter_rows(min_row=2, max_col=10, values_only=True) if f[1]]
    s1, s2 = sum(num(f[6]) for f in t), sum(x[2] for v in P.values() for x in v[1])
    ok(abs(s1 - s2) < 0.005, "parcial: TOTAL suma lo mismo que las pestañas", f"{s1:.2f} / {s2:.2f}")
    ok("CONTROL" not in wb.sheetnames and not any(w.title.startswith("CAMBIOS") for w in wb.worksheets), "el parcial no lleva CAMBIOS ni CONTROL")
    return P


def letra(c):
    n = 0
    for x in c:
        n = n * 26 + ord(x) - 64
    return n


def revisa_postventa(path, P):
    z = zipfile.ZipFile(path)
    N = set(z.namelist())
    ok(z.testzip() is None and len(N) == len(z.namelist()), "Postventa: el .xlsx está íntegro")
    X = {}

    def xml(p):
        if p not in X:
            X[p] = etree.fromstring(z.read(p))
        return X[p]

    rel, roto = {}, []
    for p in N:
        if p.endswith(".rels"):
            b = posixpath.dirname(posixpath.dirname(p))
            rr = rel[posixpath.join(b, posixpath.basename(p)[:-5])] = {}
            for e in xml(p):
                if e.get("TargetMode") != "External":
                    t = e.get("Target")
                    t = t[1:] if t.startswith("/") else posixpath.normpath(posixpath.join(b, t))
                    rr[e.get("Id")] = t
                    if t not in N:
                        roto.append(f"{p} -> {t}")
    ct = {e.get("PartName")[1:] for e in xml("[Content_Types].xml") if e.get("PartName")}
    roto += [f"tipo sin parte {p}" for p in ct - N]
    roto += [f"parte sin tipo {p}" for p in N if re.search(r"(sheet|pivotTable|pivotCache\w+)\d+\.xml$", p) and p not in ct]
    wb = xml("xl/workbook.xml")
    cid = {c.get("cacheId"): rel["xl/workbook.xml"][c.get(RI)] for c in wb.iter(S + "pivotCache")}
    ss = ["".join(t.text or "" for t in si.iter(S + "t")) for si in xml("xl/sharedStrings.xml")]
    hojas = [(s.get("name"), s.get("state", "visible"), rel["xl/workbook.xml"][s.get(RI)]) for s in wb.iter(S + "sheet")]
    vis = {n: p for n, e, p in hojas if e == "visible" and re.fullmatch(r"\d+\w*?[-_]?PV", n)}

    def txt(c):
        if c is None:
            return ""
        if c.get("t") == "s":
            return ss[int(c.findtext(S + "v"))]
        if c.get("t") == "inlineStr":
            return "".join(t.text or "" for t in c.iter(S + "t"))
        return c.findtext(S + "v") or ""

    def celdas(p):
        g, ult = {}, 0
        for fila in xml(p).find(S + "sheetData"):
            r, lc = int(fila.get("r")), 0
            if r <= ult:
                roto.append(f"{p}: fila {r} desordenada")
            ult = r
            for c in fila:
                m = re.fullmatch(r"([A-Z]+)(\d+)", c.get("r"))
                if int(m[2]) != r or letra(m[1]) <= lc:
                    roto.append(f"{p}: celda {c.get('r')} desordenada")
                lc = letra(m[1])
                g[c.get("r")] = c
        return g

    usadas, total = {}, 0.0
    for k, (tit, lin, _, _) in P.items():
        cand = [n for n, p in vis.items() if n not in usadas.values()]
        quiere = collections.Counter((a[0], a[2]) for a in lin)
        hit = None
        for n in sorted(cand, key=lambda n: clave(n) != clave(tit)):
            g = celdas(vis[n])
            rs = sorted(int(a[1:]) for a in g if re.fullmatch(r"H\d+", a) and int(a[1:]) >= 8 and g[a].find(S + "v") is not None)
            tiene = collections.Counter((txt(g.get(f"C{r}")), round(float(txt(g[f"H{r}"])), 2)) for r in rs)
            if tiene == quiere:
                hit = n
                break
        if not ok(hit is not None, f"Postventa {tit}: mismas líneas que el parcial"):
            continue
        usadas[k] = hit
        total += sum(float(txt(g[f"H{r}"])) for r in rs)
        ok(not any(txt(g.get(f"K{r}")).strip() for r in rs), f"Postventa {hit}: REPERCUSIÓN vacía")
        ci = [r for r in rs if txt(g.get(f"I{r}")).startswith("IND_") != bool(txt(g.get(f"M{r}")))]
        ok(not ci, f"Postventa {hit}: CI solo en las líneas IND_", ci[:5])
        maestra = {}
        for c in g.values():
            f = c.find(S + "f")
            if f is not None and f.get("t") == "shared" and f.text:
                maestra[f.get("si")] = (f.text, f.get("ref"))
        mal = collections.Counter()
        for r in rs:
            for col in "LNOP":
                c = g.get(f"{col}{r}")
                f = c.find(S + "f") if c is not None else None
                if f is None or (not f.text and f.get("si") not in maestra):
                    mal[col] += 1
                elif col == "N":
                    q = (f.text or maestra[f.get("si")][0]).replace(" ", "")
                    if not ('="Propiedad"),1,' in q and "<=2000,1.45" in q and "<=10000,1.35,1.25" in q):
                        mal["k antigua"] += 1
        ok(not mal, f"Postventa {hit}: todas las líneas con sus fórmulas (CD, k, INDIRECTO, TOTAL)", dict(mal))
        ok("Parcial" in txt(g.get("A5")), f"Postventa {hit}: cabecera del mes")
    ok(set(usadas.values()) == set(vis), "Postventa: solo están visibles las obras del mes", sorted(set(vis) ^ set(usadas.values())))
    esperado = sum(a[2] for v in P.values() for a in v[1])
    ok(abs(total - esperado) < 0.01, "Postventa: suma lo mismo que el parcial", f"{total:.2f} / {esperado:.2f}")

    for n in ("IMPRIMIR", "RESUMEN"):
        p = next(q for m, _, q in hojas if m == n)
        g = celdas(p)
        leen, cajas = [], []
        for t in rel[p].values():
            if "pivotTable" not in t:
                continue
            d = xml(t)
            c = next(iter(rel[t].values()))
            if cid.get(d.get("cacheId")) != c:
                roto.append(f"{t}: caché {d.get('cacheId')} equivocada")
            h = xml(c).find(f".//{S}worksheetSource").get("sheet")
            ok(xml(c).get("refreshOnLoad") == "1", f"{n}: la tabla de {h} se actualiza al abrir")
            a, b = d.find(S + "location").get("ref").split(":")
            (c1, f1), (c2, f2) = re.match(r"([A-Z]+)(\d+)", a).groups(), re.match(r"([A-Z]+)(\d+)", b).groups()
            cajas.append((letra(c1), int(f1), letra(c2), int(f2), h))
            leen.append(h)
            col = chr(ord(c1) - 1)
            rot = txt(g.get(f"{col}{int(f1) - 1}"))
            gh = celdas(next(q for m, _, q in hojas if m == h))
            ok(bool(rot) and rot.split("·")[0].strip() == txt(gh.get("A7")).strip().split("·")[0].strip(), f"{n}: el título de {h} es el de su obra", rot)
        ok(collections.Counter(leen) == collections.Counter(usadas.values()), f"{n}: una tabla dinámica por obra del mes",
           sorted((collections.Counter(leen) - collections.Counter(usadas.values())) + (collections.Counter(usadas.values()) - collections.Counter(leen))))
        for i, A in enumerate(cajas):
            for B in cajas[:i]:
                if A[0] <= B[2] and B[0] <= A[2] and A[1] <= B[3] and B[1] <= A[3]:
                    roto.append(f"{n}: se pisan las tablas de {A[4]} y {B[4]}")
    ok(not roto, "Postventa: estructura interna correcta", roto[:8])


def sospechas(H):
    """Cosas que cuadran pero conviene que las mire una persona."""
    out = []
    for k, (n, lin, _, _) in H.items():
        nv = [a for a in lin if a[7] == "NUEVO"]
        s = round(sum(a[2] for a in nv), 2)
        if s < -0.005:
            out.append(f"{n}: el mes sale negativo ({s:.2f} €).")
        for a in nv:
            if a[2] <= -1000:
                out.append(f"{n}: {a[0]} {a[6]} «{a[1][:60]}» resta {a[2]:.2f} €.")
        vist = collections.defaultdict(list)
        for a in lin:
            if abs(a[2]) >= 300 and not a[0].startswith("PT"):
                vist[a[6], re.sub(r"\W+", "", a[1].upper())[:60], a[2]].append(a)
        for (e, d, i), v in vist.items():
            if len({x[0] for x in v}) > 1 and any(x[7] == "NUEVO" for x in v) and i > 0:
                contra = sum(x[2] == -i and x[6] == e for x in lin)
                if contra < len(v) - 1:
                    out.append(f"{n}: posible duplicado de {e}, {i:.2f} €: {', '.join(sorted({x[0] for x in v}))} («{v[0][1][:50]}»).")
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--corte", required=True)
    ap.add_argument("--lineas", nargs="+", required=True)
    ap.add_argument("--detalle", required=True)
    ap.add_argument("--revisado", action="store_true", help="el detalle es la versión devuelta por Control de Costes")
    ap.add_argument("--inicio", help="primer día del ejercicio; por defecto, el 1 de enero del año del corte")
    ap.add_argument("--parcial")
    ap.add_argument("--postventa")
    ap.add_argument("--informe", default="revision.json")
    a = ap.parse_args()
    corte = dt.datetime.strptime(a.corte, "%Y-%m-%d")
    sig = datos(a.lineas)
    ids = collections.Counter((x["origen"], x["linea_id"]) for x in sig)
    ok(max(ids.values()) == 1, "ninguna línea de Sigrid repetida")
    ok(all(str(x["fecha_ef"])[:10] <= a.corte for x in sig), "ninguna línea posterior al corte")
    H, _ = revisa_detalle(a.detalle, sig, corte, a.revisado, a.inicio or f"{corte.year}-01-01")
    P = revisa_parcial(a.parcial, H) if a.parcial else None
    if a.postventa and P:
        revisa_postventa(a.postventa, P)
    sos = sospechas(H)
    r = dict(veredicto="NO APTO" if fallos else "APTO", comprobaciones_correctas=len(bien), fallos=fallos, avisos=avisos, para_mirar=sos,
             importe_mes=round(sum(x[2] for v in H.values() for x in v[1] if x[7] == "NUEVO"), 2))
    json.dump(r, open(a.informe, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print(json.dumps(r, ensure_ascii=False, indent=1))
    sys.exit(1 if fallos else 0)


if __name__ == "__main__":
    main()
