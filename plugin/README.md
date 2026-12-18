# control-costes-ruesma

Plugin de Control de Costes de Construcciones Ruesma. Trae dos skills y un agente:

- **abc**: genera el Excel del Formato ABC de una obra a partir de Sigrid
  (datamart). Se lanza pidiendo «hazme el ABC de la obra» con su código o con
  `/abc`.
- **postventa2-incurridos-mensual**: cierre mensual de los incurridos de Postventa
  (POSTV2): incurrido a origen, parcial del mes y archivo de Ana Belén. Se lanza
  pidiendo «hazme el incurrido de Postventa a» la fecha de corte.
- **revisor-incurridos** (agente): revisa esos archivos contra Sigrid, sin haber
  visto cómo se hicieron, antes de entregarlos. Lo lanza la propia skill.

## Requisitos

- Conector **bbdd-ruesma-azure** activo para quien lo use (datamart de Sigrid).
- La skill de Postventa necesita un perfil del conector que lea los partes
  (`personal`).
- En la organización: «Ejecución de código y creación de archivos» y «Skills»
  activados en la pestaña de políticas.

## Estructura

```
control-costes-ruesma/
├── .claude-plugin/plugin.json      nombre y versión del plugin
├── GUIA_USUARIO.md                 alta en Claude y en ChatGPT
├── agents/revisor-incurridos.md    agente revisor de los incurridos
├── skills/abc/
│   ├── SKILL.md                    procedimiento y reglas de negocio
│   ├── references/consultas.md     consultas SQL al datamart
│   └── scripts/genera_abc.py       genera el Excel con formato Ruesma
└── skills/postventa2-incurridos-mensual/
    ├── SKILL.md                    procedimiento de Elena Díaz y reglas
    ├── references/                 consultas, lista de revisión y adjunto en Outlook
    └── scripts/                    paso1_origen, paso2_parcial, paso3_archivo_postventa,
                                    revisa (independiente) y comun
```

## Publicar y actualizar

Repositorio `ruesma-dev/abc-skill`, con la misma forma que
`ruesma-dev/contratos-plugin`: `marketplace.json` en la raíz y el plugin en `plugin/`.

Se publica desde el taller `obra-skills` con su orden de publicación
(`docs/PUBLICACION.md` del taller), que escribe el `marketplace.json` con la
versión de `plugin.json` y genera el ZIP de la skill para ChatGPT. Para sacar una
versión nueva basta con subir `version` en `.claude-plugin/plugin.json` y añadir
su entrada al «Historial»; la versión nunca baja. El alta de los usuarios está en
`GUIA_USUARIO.md`.

## Historial

- 1.2.0 (17/12/2026): skill `postventa2-incurridos-mensual` y agente
  `revisor-incurridos`, a partir de la skill de Elena Díaz (versión del 17/12/2026).
  Validada con octubre de 2026: el parcial sale idéntico al suyo (559 líneas,
  170.341,21 €). Novedades frente a la suya: cálculos en scripts, cambio de ejercicio,
  huecos nuevos en IMPRIMIR y RESUMEN cuando hay más obras, fórmulas de k e indirecto
  corregidas y revisión independiente. Pendiente: modo de la columna del mes.
- 1.1.0 (15/10/2026): en REVISIÓN CD, dos columnas nuevas tras el importe del estudio
  de oficina técnica: «% partida» (importe de la partida sobre el coste directo con
  instalaciones) y «% acumulado» (la 00.00 abre el acumulado; el de la última partida
  es la cobertura). Las columnas de revisión del J.O., desviación, estado y
  observaciones de esa pestaña se desplazan dos posiciones; REVISIÓN CI y REVISIÓN
  INSTALACIONES no cambian. Además, el código de obra se normaliza: sin espacios
  alrededor y, si es numérico de menos de 4 cifras, completado con ceros a la
  izquierda (`NNN` → `0NNN`); los códigos con letra no se tocan. La obra se busca
  con ese código por igualdad exacta y, si no existe, la skill pregunta al usuario
  antes de usar la ficha sin el cero. `config.json` lleva el `codigo_obra` exacto que
  devolvió Q0 y `genera_abc.py` no lo transforma: el libro se rotula con la ficha de
  la que salen los datos.
- 1.0.0 (14/10/2026): skill `abc`, validada contra un ABC real de Control de Costes.
