# control-costes-ruesma

Plugin de Control de Costes de Construcciones Ruesma. Hoy trae una skill:

- **abc**: genera el Excel del Formato ABC de una obra a partir de Sigrid
  (datamart). Se lanza pidiendo «hazme el ABC de la obra 0704» o con `/abc`.

## Requisitos

- Conector **bbdd-ruesma-azure** activo para quien lo use (datamart de Sigrid).
- En la organización: «Ejecución de código y creación de archivos» y «Skills»
  activados en la pestaña de políticas.

## Estructura

```
control-costes-ruesma/
├── .claude-plugin/plugin.json      nombre y versión del plugin
└── skills/abc/
    ├── SKILL.md                    procedimiento y reglas de negocio
    ├── references/consultas.md     consultas SQL al datamart
    └── scripts/genera_abc.py       genera el Excel con formato Ruesma
```

## Publicar y actualizar

Repositorio `ruesma-dev/control-costes-plugin`, con la misma forma que
`ruesma-dev/contratos-plugin`: `marketplace.json` en la raíz y el plugin en `plugin/`.

Para sacar una versión nueva:

1. Hacer los cambios en una rama.
2. Subir el número de versión **en los dos sitios**: `plugin/.claude-plugin/plugin.json`
   y `.claude-plugin/marketplace.json`.
3. Abrir un pull request y fusionarlo en la rama principal. Con la sincronización
   automática activada en claude.ai, el cambio llega a todos en su siguiente sesión
   (un push directo a la rama principal no dispara la sincronización).

## Historial

- 1.0.0 (14/10/2026): skill `abc`, validada contra el ABC de la 0704 de Elena Díaz.
