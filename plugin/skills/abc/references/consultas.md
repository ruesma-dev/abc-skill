# Consultas del ABC sobre el datamart de Sigrid

Todas van por la herramienta `consultar` del conector **bbdd-ruesma-azure**.
Sustituye `{CODIGO}`, `{OBRA_ID}` y `{V}` (versión del master) por sus valores. Son de solo
lectura y están probadas contra una obra real (14/10/2026).

Reglas del datamart que estas consultas ya respetan, y que no hay que romper al
adaptarlas:

- `R-VERSION-MASTER`: en los ámbitos master (8 coste, 11 venta) conviven todas las
  versiones; se filtra siempre `fase_num = {V}`.
- `R-PARTIDA-CODIGO-NO-UNICO`: se une por `partida_id`, nunca por código.
- `R-VENTA-COEFICIENTES`: la venta es `importe` (sin coeficientes), nunca `importe_oficial`.
- Solo partidas hoja: los capítulos no llevan importe propio que sumar.
- Filtrar `stg.presupuesto` siempre por `obra_id` dentro de la propia tabla
  (un LEFT JOIN sin ese filtro supera los 30 s del servidor).

## Q0 · Localizar la obra

```sql
SELECT obra_id, codigo_obra, nombre_obra FROM stg.obras WHERE codigo_obra = '{CODIGO}';
```

`{CODIGO}` va ya normalizado (ver `SKILL.md`): sin espacios alrededor y, si es solo
dígitos con menos de 4, completado con ceros a la izquierda hasta 4; los códigos
con letra, tal cual. Se compara por igualdad exacta: ni `LIKE`, ni quitando ceros,
ni pasándolo a número. Motivo: casi todas las obras tienen código de 4 cifras,
pero quedan unas pocas fichas antiguas de 3 cifras, y algunas conviven en Sigrid
con la de 4 cifras con el cero delante: son dos fichas distintas, y la buena es la
de 4 cifras. Si Q0 no devuelve nada con el código normalizado, pregunta al usuario
antes de probar con el código sin el cero.

En `config.json` va el `codigo_obra` exacto que devolvió Q0 (el de la ficha
elegida, con o sin cero): `genera_abc.py` no lo transforma y rotula el libro con él.

Si el usuario da el nombre y no el código: `buscar_valor('stg.obras', 'nombre_obra', '<texto>')`.

## Q1 · Versiones del master con sus totales

```sql
WITH hojas AS (
  SELECT p.partida_id, p.categoria FROM stg.partidas p
  WHERE p.obra_id = {OBRA_ID}
    AND NOT EXISTS (SELECT 1 FROM stg.partidas c WHERE c.capitulo_padre_id = p.partida_id))
SELECT pr.ambito_id, pr.fase_num AS version, h.categoria, count(*) AS partidas,
       sum(pr.importe) AS importe,
       max(v.version_tex) AS texto, max(v.tipo_master) AS tipo, max(v.version_fec_creacion) AS fecha
FROM stg.presupuesto pr
JOIN hojas h ON h.partida_id = pr.partida_id
LEFT JOIN mart.master_versiones_tipadas v
  ON v.obra_id = pr.obra_id AND v.ambito_id = pr.ambito_id AND v.version = pr.fase_num
WHERE pr.obra_id = {OBRA_ID} AND pr.ambito_id IN (8, 11)
GROUP BY 1, 2, 3 ORDER BY 1, 2, 3;
```

De aquí salen la versión a usar, el total de venta (ámbito 11, versión V, suma de
categorías), los proporcionales (ámbito 8, versión V, categoría CP) y los totales
de control de CD y CI.

## Q2 · Capítulos de coste directo (para decidir cuáles son instalaciones)

```sql
WITH hojas AS (
  SELECT p.* FROM stg.partidas p
  WHERE p.obra_id = {OBRA_ID} AND p.categoria = 'CD'
    AND NOT EXISTS (SELECT 1 FROM stg.partidas c WHERE c.capitulo_padre_id = p.partida_id)),
x AS (
  SELECT h.partida_id,
         CASE WHEN upper(split_part(h.ruta_capitulos, ' > ', 1)) LIKE 'CD%' AND h.nivel >= 2
              THEN split_part(h.ruta_capitulos, ' > ', 1) || ' > ' || split_part(h.ruta_capitulos, ' > ', 2)
              ELSE split_part(h.ruta_capitulos, ' > ', 1) END AS ruta_cap
  FROM hojas h)
SELECT x.ruta_cap, max(c.descripcion_corta) AS descripcion, count(*) AS partidas, sum(pr.importe) AS importe
FROM stg.presupuesto pr
JOIN x ON x.partida_id = pr.partida_id
LEFT JOIN stg.partidas c ON c.obra_id = {OBRA_ID} AND c.ruta_capitulos = x.ruta_cap
WHERE pr.obra_id = {OBRA_ID} AND pr.ambito_id = 8 AND pr.fase_num = {V}
GROUP BY 1 ORDER BY 1;
```

El código de capítulo es el último segmento de `ruta_cap`. Si las instalaciones
están en un único capítulo con subcapítulos, repetir la consulta para ese
capítulo bajando un nivel (añadir el tercer segmento de la ruta) y sacar los
subcapítulos con su descripción.

## Q3 · Partidas de coste directo de la versión

```sql
WITH hojas AS (
  SELECT p.* FROM stg.partidas p
  WHERE p.obra_id = {OBRA_ID} AND p.categoria = 'CD'
    AND NOT EXISTS (SELECT 1 FROM stg.partidas c WHERE c.capitulo_padre_id = p.partida_id))
SELECT h.partida_id, h.ruta_capitulos, h.codigo_partida, h.descripcion_corta, h.unidad_medida,
       pr.cantidad, pr.precio, pr.importe
FROM stg.presupuesto pr JOIN hojas h ON h.partida_id = pr.partida_id
WHERE pr.obra_id = {OBRA_ID} AND pr.ambito_id = 8 AND pr.fase_num = {V}
ORDER BY pr.importe DESC;
```

Pásala con `limite = 2000`. Si llega `truncado: true`, no sigas: la obra tiene
más de 2.000 partidas y hay que partir la consulta por capítulos.

## Q4 · Árbol de coste indirecto de la versión

```sql
WITH pr AS (
  SELECT partida_id, cantidad, precio, importe FROM stg.presupuesto
  WHERE obra_id = {OBRA_ID} AND ambito_id = 8 AND fase_num = {V}),
p AS (SELECT * FROM stg.partidas WHERE obra_id = {OBRA_ID} AND categoria = 'CI')
SELECT p.partida_id, p.capitulo_padre_id, p.nivel, p.codigo_partida, p.descripcion_corta,
       p.unidad_medida, pr.cantidad, pr.precio, pr.importe,
       EXISTS (SELECT 1 FROM p c WHERE c.capitulo_padre_id = p.partida_id) AS es_capitulo
FROM p LEFT JOIN pr ON pr.partida_id = p.partida_id
ORDER BY p.partida_id;
```

El generador recorre el árbol, quita la raíz, las líneas sin fila en la versión
y los capítulos de primer nivel enteros a cero.
