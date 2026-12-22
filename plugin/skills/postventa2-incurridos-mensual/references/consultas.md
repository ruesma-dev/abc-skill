# Consultas a Sigrid

Hay dos fuentes. El **datamart** (conector bbdd-ruesma-azure) da todas las líneas del ejercicio, rápido y en pocas
consultas, pero se carga de madrugada. **Sigrid en tiempo real** (conector Sigrid-API-Tiempo-Real) dice cómo están ahora.
Las consultas de tiempo real (Q1-TR, Q2-TR y Q3-TR) no están en este documento: las escribe `scripts/tiempo_real.py`, con
sus parámetros, para que no haya que copiarlas a mano. Aplican las mismas reglas que las de aquí abajo, y el 21/12/2026
daban lo mismo que el datamart, partida a partida y al céntimo, salvo lo cambiado ese día.

## Datamart

Todas van por `consultar` del conector **bbdd-ruesma-azure**. Son de solo lectura y están probadas
(17/12/2026). Sustituye:

- `{CORTE}`: p. ej. `2026-11-30`.
- `{INICIO}`: 1 de enero del año del corte.
- `{VENTANA}`: igual que `{INICIO}`, salvo en el **primer cierre del año** (`--ejercicio-nuevo`), que es el 1 de
  enero del año **anterior**. Así se ven los documentos del año cerrado que se grabaron tarde; lo que ya estaba en
  el archivo de diciembre no se vuelve a contar.

Constantes: POSTV2 de Ruesma es `obra_id = 1659588` (`1-POSTV2`); el capítulo CD es `294379`. Las partidas se
unen siempre por `partida_id`, nunca por código. La condición `< 1e8` descarta los albaranes absurdos
(regla `R-ALBARAN-ABSURDO`).

## Q0 · Frescura

```sql
SELECT paso, ultimo_ok_finished_at FROM _meta.v_frescura WHERE paso IN ('build_compras','build_personal','build_stg')
```

## Q1 · Control por partida (guardar como control.json)

```sql
WITH alb AS (SELECT linea_id, fecha FROM compras.fact_compras_linea WHERE obra_id=1659588 AND tipo_doc='ALBARAN'),
f AS (
  SELECT l.partida_id, coalesce(a.fecha,l.fecha) AS fef, l.fecha AS fdoc, l.importe AS imp
  FROM compras.fact_compras_linea l LEFT JOIN alb a ON a.linea_id=l.albaran_linea_id
  WHERE l.obra_id=1659588 AND l.tipo_doc IN ('FACTURA','ABONO')
  UNION ALL SELECT partida_id, fecha, fecha, importe_pendiente_facturar FROM compras.fact_compras_linea
  WHERE obra_id=1659588 AND tipo_doc='ALBARAN' AND importe_pendiente_facturar<>0 AND abs(importe_pendiente_facturar)<1e8
  UNION ALL SELECT partida_id, fecha, fecha, importe FROM personal.partes_lineas WHERE obra_id=1659588)
SELECT btrim(p.codigo_partida) AS partida,
  count(*) FILTER (WHERE fef>='{VENTANA}' OR fdoc>='{VENTANA}') AS lineas,
  round(coalesce(sum(imp) FILTER (WHERE fef>='{VENTANA}' OR fdoc>='{VENTANA}'),0),2) AS importe_lineas,
  round(coalesce(sum(imp) FILTER (WHERE fef<'{INICIO}'),0),2) AS origen_anterior,
  round(sum(imp),2) AS origen_total
FROM f JOIN stg.partidas p ON p.partida_id=f.partida_id
WHERE p.obra_id=1659588 AND p.capitulo_padre_id=294379 AND fef<='{CORTE}'
GROUP BY 1 ORDER BY 1
```
Con `limite = 500`.

## Q2 · Nombres de las partidas (guardar como partidas.json)

```sql
SELECT btrim(codigo_partida) AS partida, descripcion_corta FROM stg.partidas
WHERE obra_id=1659588 AND capitulo_padre_id=294379 ORDER BY 1
```
Con `limite = 500`.

## Q3 · Líneas del ejercicio, por tramos de partida

Suma la columna `lineas` de Q1 en el orden en que sale y corta antes de pasar de **900 líneas**. Cada tramo
va de `{DESDE}` (incluido) a `{HASTA}` (excluido); el primero sin `>=` y el último sin `<`. Si un resultado
llega con `truncado: true` (el servidor también recorta por tamaño), pártelo en dos y repítelo.
Con `limite = 2000`.

```sql
WITH alb AS (SELECT linea_id, codigo_documento, fecha FROM compras.fact_compras_linea WHERE obra_id=1659588 AND tipo_doc='ALBARAN'),
f AS (
  SELECT l.partida_id, l.tipo_doc AS origen, l.linea_id::bigint AS linea_id, l.codigo_documento AS codigo, l.fecha AS fecha_doc,
    coalesce(a.fecha,l.fecha) AS fecha_ef, a.codigo_documento AS albaran, l.proveedor_nombre AS entidad, l.descripcion,
    l.cantidad, l.precio, l.importe, NULL::text AS unidad, NULL::text AS tipo_hora
  FROM compras.fact_compras_linea l LEFT JOIN alb a ON a.linea_id=l.albaran_linea_id
  WHERE l.obra_id=1659588 AND l.tipo_doc IN ('FACTURA','ABONO')
  UNION ALL SELECT partida_id,'ALBARAN',linea_id,codigo_documento,fecha,fecha,NULL,proveedor_nombre,descripcion,
    cantidad,precio,importe_pendiente_facturar,NULL,NULL
  FROM compras.fact_compras_linea
  WHERE obra_id=1659588 AND tipo_doc='ALBARAN' AND importe_pendiente_facturar<>0 AND abs(importe_pendiente_facturar)<1e8
  UNION ALL SELECT pl.partida_id,'PARTE',pl.linea_id,pl.codigo_parte,pl.fecha,pl.fecha,NULL,'CONSTRUCCIONES RUESMA, SA',
    r.nombre_recurso,pl.cantidad,pl.precio,pl.importe,pl.unidad,pl.tipo_hora
  FROM personal.partes_lineas pl LEFT JOIN personal.recursos r ON r.recurso_id=pl.recurso_id WHERE pl.obra_id=1659588)
SELECT btrim(p.codigo_partida) AS partida, f.origen, f.linea_id, f.codigo, f.fecha_doc, f.fecha_ef, f.albaran, f.entidad,
  f.descripcion, f.cantidad, f.precio, f.importe, f.unidad, f.tipo_hora
FROM f JOIN stg.partidas p ON p.partida_id=f.partida_id
WHERE p.obra_id=1659588 AND p.capitulo_padre_id=294379
  AND (f.fecha_ef>='{VENTANA}' OR f.fecha_doc>='{VENTANA}') AND f.fecha_ef<='{CORTE}'
  AND btrim(p.codigo_partida)>='{DESDE}' AND btrim(p.codigo_partida)<'{HASTA}'
ORDER BY 1,6,4,3
```

## Q4 · Lo imputado a POSTV2 fuera de las partidas de obra (informativa)

No entra en el incurrido. Si el total del mes es relevante, menciónalo.

```sql
SELECT l.tipo_doc, coalesce(p.ruta_capitulos,'(sin partida)') AS donde, count(*) AS lineas,
  round(sum(CASE WHEN l.tipo_doc='ALBARAN' THEN l.importe_pendiente_facturar ELSE l.importe END),2) AS importe
FROM compras.fact_compras_linea l LEFT JOIN stg.partidas p ON p.partida_id=l.partida_id
WHERE l.obra_id=1659588 AND l.fecha BETWEEN '{INICIO}' AND '{CORTE}' AND l.tipo_doc IN ('FACTURA','ABONO','ALBARAN')
  AND p.capitulo_padre_id IS DISTINCT FROM 294379 AND abs(coalesce(l.importe_pendiente_facturar,0))<1e8
GROUP BY 1,2 ORDER BY 4 DESC
```
