# Guía de usuario · control-costes-ruesma

Cómo darse de alta en el plugin de Control de Costes de Construcciones Ruesma y
en su skill **`abc`** (el Excel del Formato ABC de una obra), en **Claude** y en
**ChatGPT**, y cómo recibir las versiones nuevas.

> **Qué está comprobado y qué no.** Esta guía se escribió el 2026-10-15, antes de
> la primera alta real. Lo marcado **(sin verificar)** sale de la documentación
> de cada proveedor o de otros proyectos de Ruesma y no se ha probado todavía
> con este plugin. La primera alta desde una cuenta que no sea la de quien
> publica la hace Control de Costes; cuando esté hecha, se quitan las marcas que
> correspondan.

## Lo que hace falta en los dos casos

1. **Una cuenta de Ruesma.**
2. **El conector del datamart `bbdd-ruesma-azure`**, dado de alta en tu cuenta
   de Claude o de ChatGPT. La skill no ve Sigrid por sí misma: lee el datamart
   a través de ese conector, que es de solo lectura. La dirección del conector
   y el paso a paso del alta **no se copian aquí**: están en el documento
   `mcp_bbdd.md` del repositorio `azure-apps` (y en su guía de alta,
   `docs/ALTA_DEL_CONECTOR.md` del repositorio `mcp-bbdd`). Pídeselos a
   Sistemas si no tienes acceso.
3. La skill ejecuta un script de Python para montar el Excel, así que la
   **ejecución de código** tiene que estar permitida en tu cuenta.
3. **Solo para la skill de Postventa (`postventa2-incurridos-mensual`), y solo en Claude:** el conector
   **Sigrid-API-Tiempo-Real** con un perfil que tenga la herramienta `consultar_sigrid`. Con él, los incurridos salen
   como están en Sigrid en ese momento; sin él, la skill funciona con los datos de la carga de la madrugada y lo avisa.
   Si el conector aparece conectado pero sin herramientas, tu perfil no incluye la lectura: pídesela a IT.

## Alta en Claude

El plugin se distribuye como un **marketplace** en el repositorio de GitHub
**`ruesma-dev/abc-skill`**. El marketplace se llama `ruesma-control-costes` y
el plugin, **`control-costes-ruesma`**.

**Requisitos de la organización.** En las políticas de la organización tienen
que estar activados «Ejecución de código y creación de archivos» y «Skills».

**Acceso al repositorio.** Si `ruesma-dev/abc-skill` es **privado**, tu cuenta
de GitHub necesita **acceso de lectura** a ese repositorio, y Claude tiene que
poder usarla (la integración de GitHub autorizada en el cliente desde el que
añades el marketplace). Sin ese acceso, el marketplace no se puede añadir o no
se actualiza. **(sin verificar** cómo pide la autorización cada cliente**)**

### Añadir el marketplace e instalar el plugin

- **En Claude (escritorio o web):** en **Customize → Plugins → Add
  marketplace**, indicar `ruesma-dev/abc-skill`, y después instalar
  `control-costes-ruesma` de la lista. **(sin verificar:** la ruta del menú es
  la que usa el plugin de contratos de Ruesma**)**
- **En Claude Code (terminal):**

  ```
  /plugin marketplace add ruesma-dev/abc-skill
  /plugin install control-costes-ruesma@ruesma-control-costes
  ```

### Recibir una versión nueva

Claude **solo** ofrece la actualización cuando sube el número de versión del
plugin (el que aparece en el «Historial» de `README.md`). Si te avisan de una
versión nueva:

- **En Claude (escritorio o web):** **Customize → Plugins → Update** sobre
  `control-costes-ruesma` **(sin verificar)**, y abre una conversación nueva.
- **En Claude Code:** `/plugin marketplace update ruesma-control-costes` y
  vuelve a abrir la sesión.

### Comprobar que funciona

En una conversación nueva, pide «hazme el ABC de la obra `<código>`» o usa
`/abc`. Claude debe consultar el datamart, preguntarte lo que no tenga claro
(la versión del master, los capítulos de instalaciones) y devolver el Excel
`<obra>_FORMATO ABC.xlsx`.

## Alta en ChatGPT

En ChatGPT la skill **no llega por el marketplace**: se sube como un ZIP y cada
versión nueva se vuelve a subir a mano.

**Plan.** Hace falta un workspace **Business, Enterprise o Edu** de ChatGPT; con
una cuenta personal no se pueden compartir skills en el workspace. **(sin
verificar:** según la ayuda de OpenAI, «Skills in ChatGPT»,
help.openai.com/en/articles/20001066-skills-in-chatgpt, que no se pudo leer al
redactar esta guía**)**

### Subir la skill (lo hace quien administra el workspace)

1. Conseguir el ZIP de la versión, **`abc-<versión>.zip`** (por ejemplo
   `abc-1.1.0.zip`). Lo genera Control de Costes al publicar; dentro van
   `SKILL.md`, `references/` y `scripts/`.
2. En ChatGPT, **Plugins → Skills**, subir el ZIP y **compartirlo con el
   workspace** para que lo vean los demás. **(sin verificar)**
3. **Cada versión nueva se vuelve a subir a mano**, sustituyendo a la anterior.
   ChatGPT no se entera solo de que hay versión nueva.

### Conectar el datamart

1. Activar el **modo desarrollador** de ChatGPT, que es donde viven los
   conectores personalizados.
2. Crear un conector nuevo para `bbdd-ruesma-azure` con la dirección y los
   campos que indica la guía de alta citada arriba (`mcp_bbdd.md` en
   `azure-apps`), e iniciar sesión con la cuenta de Microsoft de Ruesma.

> **Por ChatGPT el dato sale de la organización.** ChatGPT es un tercero: los
> costes y márgenes que se consulten viajan a OpenAI. Es una decisión tomada y
> documentada en `mcp_bbdd.md`; tenlo presente antes de usarlo con datos
> sensibles.

### Comprobar que funciona

Igual que en Claude: «hazme el ABC de la obra `<código>`». Si ChatGPT no
encuentra la skill, comprueba que la versión subida es la última y que está
compartida con el workspace.

## Si algo no funciona

| Síntoma | Qué mirar |
|---|---|
| La skill dice que no puede consultar el datamart | El conector `bbdd-ruesma-azure` no está dado de alta o no has iniciado sesión en él |
| No aparece la versión nueva en Claude | Que la versión haya subido de verdad y que hayas pulsado actualizar; abre una conversación nueva |
| No se puede añadir el marketplace | Acceso de lectura a `ruesma-dev/abc-skill` desde tu cuenta de GitHub |
| El Excel no se genera | Que la ejecución de código esté permitida en tu cuenta o en la organización |
