# Lista de revisión

La sigue el agente `revisor-incurridos` o, si no hay agentes, quien hace el trabajo, empezando de cero.

1. **Script de revisión** (no comparte código con los pasos 1-3):
   ```bash
   python scripts/revisa.py --corte 2026-11-30 --lineas lineas_al_dia.json --control-tr control_tr.json --detalle "<detalle>.xlsx" [--revisado] \
     [--parcial "<parcial>.xlsx"] [--postventa "<archivo de Ana Belén>.xlsx"] [--borradas ALBARAN:<id> PARTE:<id>] --informe revision.json
   ```
   Tarda unos dos minutos con los tres archivos: dale un límite de cinco. Cualquier `fallos` es NO APTO.
   Sin tiempo real: `--lineas l1.json l2.json …` (las del datamart) y sin `--control-tr`; el script lo avisa.
2. **Sigrid otra vez, con una consulta propia.** Los JSON pueden estar mal sacados: suma en SQL, sin mirar
   los archivos, el incurrido de POSTV2 hasta el corte (facturas y abonos con la fecha de su albarán +
   albaranes pendientes + partes) y compáralo con el total de los JSON. Hazlo en el **datamart** y mira su frescura (Q0). Si las líneas
   están puestas al día con tiempo real, lo que difieran del datamart tiene que explicarse documento a documento: o está en
   `cambios_desde_la_carga` de `informe_tr.json`, o el datamart se ha vuelto a cargar después de esa lectura y ya lo recoge
   (entonces la diferencia es menor que la del informe). Una diferencia que no sea ni lo uno ni lo otro es un fallo. Si tienes `consultar_sigrid`, comprueba además en Sigrid dos o tres de esos documentos (que el borrado ya no
   existe, que el nuevo está) con una consulta corta, de una en una; no repitas las consultas grandes. Si te pasan líneas de `--borradas` (cierre sin tiempo real), el datamart aún las trae: pregunta quién confirmó el borrado y, si tienes `consultar_sigrid`, compruébalo. Comprueba dos obras al azar y la de
   mayor importe, partida a partida. Tienen que coincidir al céntimo.
3. **Lo que Control de Costes tocó** (pasos 2 y 3): con el detalle ya revisado, añade `--revisado`. Las líneas
   que faltan o que se han cambiado a mano salen como avisos, no como fallos: dilas una a una. Lo que sí tiene
   que cumplirse es que la columna del mes coincida con las líneas NUEVO.
   En el **primer cierre del año**, además, comprueba el aviso de las líneas del ejercicio anterior: el «hasta 31/12»
   de cada obra tiene que ser el total del archivo de diciembre, y cualquier documento de ese año que no estuviera
   en él tiene que aparecer como NUEVO.
4. **Una a una, las de `para_mirar`.** Búscalas en Sigrid (el texto de la línea del parte, el albarán de origen
   de la factura) y di en una frase qué son: corrección de otro mes, duplicado probable, abono… Un duplicado
   probable no es un fallo: es una pregunta para Control de Costes.
5. **¿Es creíble?** Compara el mes con los anteriores del cuadro. Un mes que se sale mucho de lo normal, o una
   obra que pasa de nada a ser de las mayores, se menciona con su causa.
6. **El archivo de Ana Belén** (es también el parcial que se entrega): REPERCUSIÓN vacía, 1 título y 1 tabla por obra en
   IMPRIMIR y RESUMEN, ninguna obra del mes anterior a la vista. Las obras sin incurrido, ocultas y sin datos; debajo de las
   líneas del mes, ningún importe suelto en CI; la cabecera A5 de cada pestaña dice su obra. Al final, a la vista, TOTAL,
   INDIRECTOS, TABLA RESUMEN OBRAS y TOTAL INCURRIDO OBRAS, iguales a las del parcial y con los ajustes a mano del detalle
   revisado. Lo comprueba el script; confirma a ojo los nombres de las obras nuevas.
7. **Lo que se ve sin habilitar la edición.** Totales y tablas dinámicas llevan guardado su resultado, y coincide con las
   líneas. Cada caché tiene sus propios registros. Lo comprueba el script en los tres archivos.

Salida, sin más texto:

- **Veredicto:** APTO o NO APTO.
- **Fallos:** qué, dónde y qué cifra debería salir.
- **Para mirar:** lista corta, ordenada por importe, con su explicación.
- **No comprobado:** lo que no se ha podido verificar. Siempre incluye que el archivo no se ha abierto en Excel,
  si es así.
