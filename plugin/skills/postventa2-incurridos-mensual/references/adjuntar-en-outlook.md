# Adjuntar el archivo de Postventa con el ordenador de Elena

Solo si lo pide y su ordenador (Windows) está enlazado desde la app de escritorio de Claude.

1. Guarda el archivo de Postventa (`AAAA.MM POSTVENTA_DETALLE COSTE INCURRIDO.xlsx`) en su carpeta Descargas: pide acceso a `~/Downloads` con `device_request_folder_access` si no
   está conectada y escríbelo con `device_commit_files`.
2. Pide acceso a Outlook clásico con `computer_resolve_access`
   (`c:\program files (x86)\microsoft office\root\office16\outlook.exe`) y `computer_request_access`. No pidas
   la Outlook nueva ni el Explorador. Si la captura no muestra Outlook, cambia de monitor con `computer_switch_display`.
3. Abre el borrador, **Adjuntar archivo → Examinar este equipo…**, escribe la ruta completa y pulsa Intro.
   Comprueba en la captura que el adjunto aparece con su tamaño.
4. Guarda con Ctrl+G. **No lo envíes.** Al terminar, `computer_release_lock`.

Si el ordenador no está disponible o se rechaza el permiso, deja el borrador y di que falta el adjunto.
