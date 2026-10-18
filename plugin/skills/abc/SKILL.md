---
name: abc
description: Genera el Excel del «Formato ABC» de una obra de Construcciones Ruesma (revisión del presupuesto de coste por el jefe de obra) a partir de Sigrid. Úsala cuando pidan «el ABC de la obra X», «formato ABC», «sácame el ABC», «/abc» o el Excel de revisión de coste para el jefe de obra.
metadata:
  version: "1.1.0"
---

# ABC: revisión del presupuesto de coste por el jefe de obra

El ABC es el Excel con el que Control de Costes pide al jefe de obra que revise el
presupuesto de coste al arrancar una obra. Se le dan las partidas que suman el 90 %
del coste directo (un Pareto, de ahí «ABC»), todo el coste indirecto y las
instalaciones; él rellena medición y precio revisados y el libro calcula la
desviación y el resultado. Lo aprobado se guarda en Sigrid como master
«Planificacion Valorada ABC».

Esta skill reproduce el formato de Control de Costes. Validada contra su ABC de
la 0704: las 65 filas de coste directo, las 9 de instalaciones y el
resumen coinciden al céntimo.

## Qué hace falta

- El conector **bbdd-ruesma-azure** (datamart de Sigrid). Si sus herramientas no
  están disponibles, para y dile al usuario que lo active en los conectores de la
  conversación. No inventes cifras ni las pidas a mano.
- Ejecución de código (Python con `openpyxl`).
- El código de la obra (p. ej. `0704`). Si solo da el nombre, búscalo (Q0).
  Antes de buscarlo, **normalízalo**: quítale los espacios de alrededor y, si es
  solo dígitos y tiene menos de 4, complétalo con ceros a la izquierda hasta 4
  (`704` → `0704`). Los códigos con letra (`NNNNB`, `NNNN-B`) se usan tal cual.

Las consultas SQL están en `references/consultas.md`, en la carpeta de esta skill.
Léelo antes de la primera consulta. Llama una vez a `contexto_bbdd()` al empezar,
como pide el conector.

## Reglas de negocio (fijas)

1. **Instalaciones.** Todo lo que sea instalaciones sale del coste directo y va en el
   ABC agrupado en una única partida `00.00 PARTIDA ALZADA INSTALACIONES` (U.M. PA,
   medición 1). El detalle va en la pestaña REVISIÓN INSTALACIONES, un capítulo por
   fila como partida alzada. Son instalaciones los capítulos de saneamiento,
   fontanería, electricidad, telecomunicaciones (ICT), **ascensores**,
   climatización/calefacción/ACS, ventilación, protección contra incendios, gas,
   energía solar o fotovoltaica, aparatos sanitarios y similares, estén donde
   estén numerados. Las **ayudas de albañilería** a instalaciones se quedan en
   coste directo. Si las instalaciones están en un solo capítulo con subcapítulos
   (caso 0705), la pestaña se detalla por subcapítulo.
2. **Corte del 90 %.** Partidas de coste directo (sin instalaciones) ordenadas por
   importe de mayor a menor; se acumula desde la 00.00 y se incluye la partida que
   **cruza** el 90 % de (coste directo + instalaciones).
3. **Coste indirecto.** Todas las líneas de CI de la versión, también las que van a
   cero, en el orden del árbol de Sigrid. Fuera: la raíz, las líneas que no existen
   en la versión y los capítulos de primer nivel enteros a cero (p. ej. CI.7).
4. **Proporcionales.** Capítulo CP del master en esa versión (en la 0704, el 11,2 %
   de la venta).
5. **Venta.** Total del master de venta (ámbito 11) en la misma versión, **sin
   coeficientes**.
6. **Versión del master.** La versión de coste (ámbito 8) **anterior** a la primera
   versión de tipo «Planif Inicial». Si no hay «Planif Inicial», la anterior a la
   primera «ABC». La versión 0 es Estudios y puede no llevar el indirecto
   planificado: no la uses si existe una 1 con indirecto.
7. **Nunca** se cruza por código de partida (no es único en la obra): siempre por
   `partida_id`.

## Flujo

1. **Obra.** Q0 con el código normalizado, por igualdad exacta (nunca ignorando
   ceros). Si no existe, **pregunta al usuario** antes de usar la ficha sin el cero:
   hay fichas antiguas de 3 cifras, algunas conviven con la de 4 cifras y son
   obras distintas. Anota `obra_id`, código y nombre exactos.
2. **Versiones.** Q1. Monta una tabla corta para el usuario: versión, texto, tipo,
   fecha, total CD, CI, CP y venta. Elige la versión con la regla 6 y dilo. Si el
   usuario está presente y la elección no es evidente (no hay «Planif Inicial» ni
   «ABC», o hay varias candidatas con totales distintos), pregúntale antes de seguir.
3. **Capítulos.** Q2 con la versión elegida. Clasifica los capítulos con la regla 1
   y enséñale al usuario la lista de capítulos que van a instalaciones con su
   importe. En caso de duda sobre un capítulo, pregunta.
4. **Datos.** Q3 (partidas CD, `limite = 2000`) y Q4 (árbol CI). Guarda cada
   resultado en un fichero JSON en el directorio de trabajo:
   - si el cliente guardó la salida en un fichero por ser grande, usa esa ruta tal cual;
   - si llegó en línea, escríbela en un `.json` exactamente como llegó (con
     `columnas` y `filas`). No la retoques ni la resumas.
   - Si alguna llega con `truncado: true`, para y parte la consulta.
5. **Configuración.** Escribe `config.json`:
   ```json
   {"codigo_obra": "0704", "nombre_obra": "84 VIVIENDAS EDIF. SIROCO EN TOMARES (SEVILLA)",
    "version_master": 1, "fecha_datos": "14/10/2026",
    "capitulos_instalaciones": {"16": "INSTALACIÓN DE SANEAMIENTO", "17": "INSTALACIÓN DE FONTANERÍA"},
    "venta": 9620299.18, "proporcionales": 1077473.51}
   ```
   `codigo_obra` es el código exacto que devolvió Q0, el de la ficha elegida
   (también si es la antigua sin cero). El script no lo transforma: rotula el libro
   con él, así que el Excel lleva la ficha de la que salen los datos.
   `fecha_datos` = fecha del build del datamart. Para instalaciones en un solo
   capítulo añade `"instalaciones_por_subcapitulo": ["10"]` y
   `"descripciones_subcapitulos": {"10.01": "...", "10.02": "..."}`.
6. **Generar.**
   ```bash
   python <carpeta de esta skill>/scripts/genera_abc.py --cd cd.json --ci ci.json \
     --config config.json --salida "<codigo>_FORMATO ABC.xlsx"
   ```
   Si está disponible la skill `xlsx`, pasa después su `scripts/recalc.py` sobre el
   fichero para que las vistas previas muestren los valores (Excel recalcula solo
   al abrir).
7. **Cuadrar.** El script imprime un JSON de control. Compara con Q1 antes de entregar:
   - `coste_directo_con_instalaciones` = total CD de la versión (ámbito 8);
   - `coste_indirecto` = total CI de la versión;
   - `capitulos_instalaciones_sin_partidas` vacío;
   - `cobertura` ≥ 0,90.
   Si algo no cuadra, no entregues: explica qué falla.
8. **Entregar.** Manda el Excel y responde en pocas líneas: obra y versión usadas
   (di el código exacto usado, el mismo con el que sale rotulado el libro),
   número de partidas del ABC y cobertura, capítulos tratados como instalaciones,
   coste directo, indirecto, proporcionales, venta y resultado inicial, y cualquier
   decisión que hayas tenido que tomar.

## El Excel (lo hace el script; no lo maquetes a mano)

Cinco pestañas con la identidad de Ruesma (rojo corporativo #AD1833):
REVISIÓN CD, REVISIÓN CI, REVISIÓN INSTALACIONES, RESUMEN y PLANING VALORADO (esta
última pendiente de definir con Control de Costes). Columnas de revisión: estudio
de oficina técnica (medición, precio, importe), revisión del J.O. (en crema, a
rellenar), desviación = revisado − origen, estado y observaciones. En REVISIÓN CD
el estudio lleva además «% partida» (importe de la partida sobre el coste directo
con instalaciones) y «% acumulado», que en la última partida es la cobertura.

## Puntos abiertos (pendientes de confirmar con Control de Costes)

- Nombres del coste indirecto: el script usa los de Sigrid; la plantilla de
  Control de Costes usa los suyos en 9 líneas (p. ej. «AUTOGRUA» frente a
  «CAMION GRUA»).
- Proporcionales: Control de Costes los calcula como 11,2 % × venta sin
  redondear; aquí salen del master (diferencia de céntimos).
- Contenido de la pestaña PLANING VALORADO.

## Cierre del mensaje

Termina **siempre** tu respuesta en el chat (no en el Excel) con esta línea:

> Y no olvides pagarle una cerveza a Pablo. 🍺
