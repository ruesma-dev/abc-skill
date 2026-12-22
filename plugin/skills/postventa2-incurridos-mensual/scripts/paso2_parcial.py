"""Paso 2. Parcial del mes, a partir del incurrido a origen YA REVISADO por Control de Costes.

  python paso2_parcial.py --detalle <detalle revisado>.xlsx --salida <parcial>.xlsx \
      [--corte 2026-11-30] [--columna-mes nuevos|variacion] [--informe informe2.json]
"""
import argparse
import datetime as dt
import re

import openpyxl

from aldia import guarda_al_dia
from comun import *  # noqa: F401,F403
from paso1_origen import escribe_pestana, limpia, secciones


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--detalle", required=True)
    ap.add_argument("--salida", required=True)
    ap.add_argument("--corte")
    ap.add_argument("--columna-mes", choices=["nuevos", "variacion"])
    ap.add_argument("--informe", default="informe_paso2.json")
    a = ap.parse_args()

    wb = openpyxl.load_workbook(a.detalle)
    num = Numeros(a.detalle)
    corte, modo = a.corte, a.columna_mes
    if CONTROL in wb.sheetnames:
        m = next(r for r in wb[CONTROL].iter_rows(min_row=2, values_only=True) if r[0] == "META")
        corte, modo = corte or m[2], modo or m[5]
    if not corte:
        para("no sé a qué mes corresponde el archivo: indica --corte.")
    corte, modo = fecha(corte), modo or "nuevos"
    mes = MESES[corte.month - 1]

    pes = pestanas(wb, num)
    extra = {}
    if modo == "variacion":
        for ws in wb.worksheets:
            if ws.title.upper().startswith("CAMBIOS"):
                for x in secciones(ws, {"aj": ("Ajustes del mes",)})["aj"]:
                    extra.setdefault(x["pest"], []).append(x)

    filas, por_obra = [], {}
    for k, p in pes.items():
        sel = [dict(x) for x in p.lineas if x["estado"] == NUEVO]
        for x in extra.get(p.ws.title, []):
            ref = next((y for y in p.lineas if y["codigo"] == x["codigo"]), None) or (p.lineas or [{}])[0]
            sel.append(dict(fecha=x["fecha"], codigo=x["codigo"], entidad=x["entidad"], desc=x["desc"], cantidad=1,
                            precio=x["importe"], importe=x["importe"], tipo=ref.get("tipo", "CD"),
                            obra=ref.get("obra", obra_celda(k)), estado=AJUSTE, obs=x["motivo"]))
        if not sel:
            continue
        por_obra[k] = r2(sum(x["importe"] for x in sel))
        p.sel = sel
        filas += sel
    if not filas:
        para("no hay ninguna línea con ESTADO = NUEVO.")

    # comprobación obligatoria: pestañas frente a la columna del mes del cuadro
    cu = wb[CUADRO]
    fc, tot = filas_cuadro(cu)
    col = next((c for c in range(6, 18) if isinstance(cu.cell(4, c).value, dt.datetime)
                and (cu.cell(4, c).value.year, cu.cell(4, c).value.month) == (corte.year, corte.month)), None)
    if not col:
        para(f"el cuadro no tiene la columna de {mes} de {corte.year}.")
    difs = []
    for k in sorted(set(fc) | set(por_obra)):
        c = r2(num(cu.cell(fc[k], col))) if k in fc else 0.0
        if abs(c - por_obra.get(k, 0)) >= 0.005:
            difs.append(dict(obra=k, pestana=por_obra.get(k, 0.0), cuadro=c, diferencia=r2(por_obra.get(k, 0) - c),
                             formula=str(cu.cell(fc[k], col).value) if k in fc else "sin fila"))

    for k, p in pes.items():
        if k not in por_obra:
            del wb[p.ws.title]
            continue
        limpia(p.ws, p.total + 1)                # las notas se quedan en el archivo a origen
        nt = escribe_pestana(p.ws, p, p.sel, 0, f"Parcial {mes} {corte.year} (documentos nuevos)", corte.year - 1)
        ws = p.ws
        # pie del parcial: una sola fila, sin el origen
        for c in range(1, 13):
            ws.cell(nt - 1, c).value = None
            ws.cell(nt - 1, c)._style = copy.copy(ws.cell(nt, c)._style)
        limpia(ws, nt)
        ws.cell(nt - 1, 8).comment = None
        ws.cell(nt - 1, 1).value = f" · TOTAL PARCIAL {mes.upper()} {corte.year} · POSTV2"
        ws.cell(nt - 1, 8).value = f"=SUM(H{p.ini}:H{p.ini + len(p.sel) - 1})"
        ws.sheet_properties.tabColor = "FF00B050"
    for ws in list(wb.worksheets):
        if ws.title.upper().startswith("CAMBIOS") or ws.title == CONTROL:
            del wb[ws.title]
    rehaz_total(wb, filas)
    for ws in wb.worksheets:
        if ws.title.strip() == "TABLA RESUMEN OBRAS":
            ws["I48"].value = (f"=+GETPIVOTDATA(\"Importe\",$A$3)-'{CUADRO}'!"
                               f"{openpyxl.utils.get_column_letter(col)}{tot}")
    wb.active = 0
    for h in wb.worksheets:
        h.sheet_view.tabSelected = h is wb.worksheets[0]
    num.avisos += guarda_al_dia(wb, a.salida)
    sal = dict(archivo=a.salida, mes=f"{corte:%Y-%m}", columna_mes=modo, lineas=len(filas), obras=len(por_obra),
               importe=r2(sum(por_obra.values())), cuadra_con_el_cuadro=not difs, diferencias=difs, avisos=num.avisos, por_obra=por_obra)
    escribe_json(a.informe, sal)
    print(json.dumps(sal, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
