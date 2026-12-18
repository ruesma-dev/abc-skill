---
name: postventa2-incurridos-mensual
description: Cierre mensual de los incurridos de Postventa (obra POSTV2) de Construcciones Ruesma desde Sigrid. Actualiza el incurrido a origen, saca el parcial del mes, rellena con él el archivo de Ana Belén (DETALLE COSTE INCURRIDO) y prepara el correo a Postventa. Úsala cuando pidan «el incurrido de Postventa», «los incurridos de POSTV2», «el parcial de Postventa de noviembre», «rellena el archivo de Ana Belén» o «/postventa2-incurridos-mensual».
metadata:
  version: "2.0.0"
---

# Incurridos de POSTV2 · Postventa 2: cierre mensual

Procedimiento de Elena Díaz (Control de Costes). Salen tres archivos, en este orden:

| Paso | Archivo | Para quién |
|---|---|---|
| 1 | `AAAAMMDD_POSTVENTA_DETALLEINCURRIDO.xlsx`: incurrido a origen, con la hoja CAMBIOS | Control de Costes, que lo **revisa y ajusta** |
| 2 | `AAAAMMDD_POSTVENTA_PARCIAL_<MES>.xlsx`: solo los documentos nuevos del mes | Postventa |
| 3 | `AAAA.MM POSTVENTA_DETALLE COSTE INCURRIDO.xlsx`: el archivo de Ana Belén, relleno | Ana Belén, que solo pone la repercusión |

**Entre el paso 1 y el 2 hay una parada obligatoria**: los pasos 2 y 3 salen del archivo que
devuelve revisado Control de Costes, nunca del recién generado, salvo que digan
expresamente que vale tal cual.

Los cálculos los hacen los scripts de `scripts/`. No rehagas a mano lo que hacen ni retoques los
Excel con código propio: si un script para con `PARADA: …`, lee el motivo y resuélvelo.

## Qué hace falta

- El conector **bbdd-ruesma-azure** con un perfil que lea `personal` (los partes). Si no está activo
  o devuelve «permission denied», para y dilo: sin los partes el incurrido sale corto.
- Ejecución de código (Python con `openpyxl` y `lxml`).
- **Paso 1:**
  - El último incurrido a origen **ya revisado** (el del mes anterior). Es la referencia para saber qué es nuevo.
  - La fecha de corte: normalmente, el último día del mes que se cierra.
  - El archivo de cierre del año anterior, solo si el script deja facturas «pendientes de decidir».
- **Paso 3:** el archivo de Ana Belén del mes anterior. Si pesa más de 10 MB no se puede descargar
  del correo con el conector: pide que lo adjunten al chat o que den acceso a su carpeta.

Si falta algo de lo que necesita el paso que toca, pídelo antes de empezar. Trabaja siempre sobre
copias: los originales no se modifican.

## Reglas de negocio

1. **Incurrido** = facturas y abonos + albaranes pendientes de facturar + partes de trabajo, imputados a
   cada partida `CD > xxxx` de POSTV2 en Construcciones Ruesma. La ficha de Porsan (28-POSTV2) no entra.
2. **Fecha.** Una factura que viene de un albarán cuenta en la fecha del albarán: un albarán de octubre
   facturado en noviembre es de octubre. Sin albarán, cuenta la fecha de la factura.
3. Un albarán **facturado de más** (pendiente negativo) resta.
4. **TIPO** de las líneas nuevas: partes por horas, CD_PP; partes mensuales, IND_MO; vehículo, kilómetros
   y AYVENS, IND_VE; resto de consumos (teléfono, gasoil, cajas), IND_CO; resto de proveedores, CD.
   Las que ya estaban conservan su TIPO.
5. **Estados** frente al mes anterior: NUEVO (verde), FACTURA que sustituye a un albarán (naranja),
   MODIFICADO (amarillo). Lo que desaparece de Sigrid va a la hoja CAMBIOS con su motivo.
6. **Decisiones que se arrastran solas** de un mes a otro en CAMBIOS: las líneas que Control de Costes
   decidió dejar fuera (o quitó al revisar) y las facturas ya computadas en el cierre del año anterior.
7. **«Hasta 31/12»** se conserva como está en el archivo, aunque Sigrid dé otra cifra (0620 y 0651 en 2026).
   Si difiere, el script avisa.
8. En **TOTAL INCURRIDO OBRAS** solo cambian el término de POSTV2 de la columna D y la columna del mes.
   Los meses anteriores los ajusta Control de Costes.
9. La **REPERCUSIÓN** se deja siempre vacía: es de Ana Belén.

### Columna del mes (pendiente de confirmar con Control de Costes)

`--columna-mes` admite dos modos:

- `nuevos` (**por defecto**, el de siempre): suma solo las líneas NUEVO. Las bajas, modificaciones y
  facturas con importe distinto al de su albarán quedan en la lista «Ajustes del mes» y descuadran la
  columna S hasta que se ajustan a mano.
- `variacion`: suma también esos ajustes. El cuadro cuadra solo y el parcial lleva líneas AJUSTE con su
  motivo.

No uses `variacion` si Control de Costes no lo ha pedido.

## Paso 1 · Incurrido a origen

1. Lee `references/consultas.md`. Llama a `contexto_bbdd()` una vez y comprueba la frescura (Q0): la
   carga tiene que ser de hoy; si no, dilo.
2. Lanza Q1 (control por partida) y Q2 (partidas). Con los recuentos de Q1, reparte Q3 en tramos de
   **900 líneas como mucho** y lánzalos todos. Guarda cada resultado en un `.json` tal como llega
   (si el cliente ya lo guardó en un fichero, usa esa ruta). No copies ni resumas filas a mano.
3. Genera:
   ```bash
   python scripts/paso1_origen.py --base "<mes anterior revisado>.xlsx" --lineas l1.json l2.json … \
     --control control.json --partidas partidas.json --corte 2026-11-30 --fecha-datos 17/12/2026 \
     --salida "AAAAMMDD_POSTVENTA_DETALLEINCURRIDO.xlsx" --informe informe1.json
   ```
   El script comprueba que las líneas suman lo que dice Q1, partida a partida, y para si falta algún tramo.
4. Si `pendientes_de_decidir` no está vacío, pide el archivo de cierre y repite con `--cierre`.
5. **Primer cierre del año** (corte en enero): usa como base el archivo de **diciembre ya revisado**, con
   `--ejercicio-nuevo`, y en Q1 y Q3 la `{VENTANA}` que indica `references/consultas.md`. Lo que ya estaba en
   él no se vuelve a contar; las columnas pasan al año nuevo. Los documentos del año cerrado que se grabaron
   tarde entran como NUEVO y salen uno a uno en `avisos`: enséñaselos a Control de Costes. El archivo de
   diciembre es la lista de documentos computados: que no se pierda.
6. Pasa el revisor (más abajo) y entrega. Cuenta en pocas líneas: total a origen, nuevo del mes,
   pestañas nuevas, ajustes, descuadres de la columna S, los `avisos` y **lo que hay que mirar**: obras en
   negativo, líneas grandes que restan, posibles duplicados, líneas que siguen fuera. Di también cuánto da la
   comprobación de la celda I48 de TABLA RESUMEN OBRAS (`comprobacion_I48`) y de qué obras viene.
7. **Para.** Pide que lo revisen, hagan sus ajustes y lo devuelvan. Diles que, si una línea no debe
   contar este mes, borren su marca NUEVO (sigue en el origen) y, si no debe contar nunca, borren la
   línea (el mes siguiente se recordará). En los dos casos hay que ajustar también la columna del mes del
   cuadro y, si borran la línea, además la columna D.

## Paso 2 · Parcial del mes

```bash
python scripts/paso2_parcial.py --detalle "<detalle revisado>.xlsx" \
  --salida "AAAAMMDD_POSTVENTA_PARCIAL_<MES>.xlsx" --informe informe2.json
```

`cuadra_con_el_cuadro` tiene que ser `true`. Si no, `diferencias` dice en qué obra no coincide la pestaña
con la columna del mes: enséñaselo a Control de Costes y **no lo corrijas por tu cuenta**.

## Paso 3 · Archivo de Ana Belén

```bash
python scripts/paso3_archivo_postventa.py --parcial "<parcial>.xlsx" --archivo "<archivo del mes anterior>.xlsx" \
  --mes 2026-11 --salida "2026.11 POSTVENTA_DETALLE COSTE INCURRIDO.xlsx" --informe informe3.json
```

- Cambia las líneas del mes en la pestaña de cada obra, oculta las obras sin movimiento (conservan sus
  datos), reabre las que vuelven y crea las que no existían.
- En IMPRIMIR y RESUMEN deja un título y una tabla dinámica por obra. Las que entran ocupan el hueco de
  las que salen; si no hay bastantes, añade huecos y baja los cuadros INCURRIDO TEÓRICO / REAL.
- Vacía los importes escritos a mano en esos cuadros.
- **Corrige dos fallos de las fórmulas** del archivo (decisión de Pablo Gris, 17/12/2026), solo en las
  obras del mes y en «Mi base»; los meses cerrados no se tocan:
  - repone las fórmulas de k e INDIRECTO REPERCUTIDO donde había un número fijo (`formulas_repuestas`). Lo que
    paga la **PROPIEDAD** lleva k = 1, como lo ponía a mano Ana Belén (22 de 22 líneas en octubre de 2026); ahora
    lo hace la fórmula. Igual que antes, RUESMA POSTVENTA y RUESMA OBRA llevan 1;
  - la k de una línea de exactamente 2.000 € o 10.000 € daba 0 y anulaba la línea. Ahora hasta 2.000 € es
    1,45; hasta 10.000 €, 1,35; por encima, 1,25. Si hay alguna, sale en `en_el_limite_de_k`.

Al entregarlo, di qué fórmulas se han repuesto y avisa de que: hay que pulsar **Habilitar edición** al
abrirlo; las tablas dinámicas salen vacías hasta que Ana Belén ponga la repercusión y actualice
(Datos → Actualizar todo); la repercusión se
escribe exactamente como siempre (PROPIEDAD, RUESMA POSTVENTA, RUESMA OBRA o el proveedor), porque una errata
cambia la k, y un nombre nuevo puede quedar oculto en el filtro de la tabla; y, si Excel ofrece reparar el archivo, no lo acepten y avisen a IT.

## Revisor (obligatorio antes de cada entrega)

Nada se entrega sin pasar por el agente **`control-costes-ruesma:revisor-incurridos`**, que no ha visto
cómo se ha hecho el trabajo. Pásale solo: la fecha de corte, el modo de la columna del mes, las rutas de
los JSON de Sigrid y las rutas de los archivos que existan (detalle, parcial, archivo de Postventa). No le
cuentes tus conclusiones.

- **NO APTO:** no entregues. Corrige la causa, vuelve a generar y vuelve a pasarlo. Si a la segunda sigue
  igual, para y explica qué falla.
- **APTO:** entrega y añade al mensaje los avisos y lo que el revisor pide mirar.

Si en este entorno no hay agentes, haz tú la misma revisión desde cero siguiendo
`references/revision.md`, y dilo en la entrega.

## Entrega y correo

Envía los archivos con SendUserFile. El correo a Postventa se prepara solo cuando Control de Costes da el
parcial por bueno:

- Para: Ana Belén Bello <abbello@ruesma.es>. CC: Antonio de Vicente <adevicente@ruesma.es>,
  Jose Mariano Aguado <jmaguado@ruesma.es>, Carlos Posada <cposada@ruesma.es>,
  Juan Romero <jromero@ruesma.es>.
- Asunto: `Incurridos Postventa <mes> AAAA`. Adjunto: **solo el parcial**.
- Cuerpo: «Buenos días: Adjunto el incurrido del mes de <mes> de Postventa. Un saludo, Elena».

Créalo como **borrador** con `outlook_create_draft`. **No lo envíes**: lo revisa y lo envía Elena. El
conector no adjunta archivos, así que di que falta adjuntar el parcial a mano. Si Elena pide que lo adjuntes
tú y su ordenador está enlazado, sigue `references/adjuntar-en-outlook.md`.
