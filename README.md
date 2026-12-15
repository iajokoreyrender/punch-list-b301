# Punch list · GUINDI Arquitectos

App web independiente para la punch list de obra. No depende de la app de reportes
fotográficos ni la toca. Un solo archivo de datos por teléfono, sin servidor ni cuentas.

## Qué hace

- **Proyectos** con sus áreas definidas al arrancar: jerarquía de dos niveles (grupo y
  área) en el orden en que se escriben. Ese orden manda en las tres vistas y en el PDF.
- **Arranca vacía**: una instalación nueva no trae proyectos, detalles ni contratistas.
  En la pantalla de inicio hay dos caminos: crear un proyecto desde cero, o usar la
  plantilla con las 20 áreas de Ventanas B-301 en 12 grupos (ver `TPL_AREAS` en app.js),
  que solo trae nombres de áreas y su orden, sin datos de obra.
- **Detalles**: semana, área, descripción, contratista, fecha de inicio, fecha de término,
  estatus y comentario. Sin fotos.
- **Contratista** es campo abierto; los nombres usados se guardan y aparecen como
  sugerencia (datalist) la próxima vez.
- **Estatus**: PENDIENTE, EN PROCESO, TERMINADO, COTIZACION, COMPRA, DEFINICION
  (mismas palabras que el Excel de José, sin acentos).
- **«Ya está hecho»**: cada detalle trae el botón en la propia lista, sin abrir el editor. Un toque
  lo pasa a TERMINADO y le pone sola la fecha de término del día; el aviso que sale trae Deshacer, y
  el detalle guarda de dónde venía para deshacerlo después (con Deshacer la fecha se limpia). La fecha
  se guarda como las demás, así que el Excel y el PDF la llevan. Si se edita el detalle a mano, el
  Deshacer deja de aplicar.
- **Vistas**: por contratista (principal, con conteo por estatus y "desde cuándo")
  y por área, en el orden de áreas del proyecto. La vista por semana se quitó el
  14 dic 2026: la fecha de cada detalle basta. Filtros por estatus, semana y contratista.
- **Área al agregar**: el editor abre con la última área usada en ese proyecto, para
  meter varios detalles seguidos en el mismo espacio sin volver a elegirla. Se puede
  cambiar cuando haga falta. Si no hay ninguna usada todavía, abre en la primera área.
- **Exportar**: Excel (.xlsx) y PDF, siempre el proyecto completo (los filtros de la
  pantalla no recortan la exportación; la pantalla de exportar lo dice).
- **Respaldo**: guardar y cargar un .json con todo (proyectos, áreas, detalles y
  contratistas). Cargar un respaldo reemplaza lo que haya en el teléfono, después de
  confirmarlo.

## Archivos

    index.html      estructura y pantallas
    app.css         estilos
    app.js          toda la lógica (datos, vistas, Excel y PDF)
    logo.png        marca GUINDI limpia
    icon-*.png      iconos de la app instalable
    manifest.json   para instalarla en Android
    sw.js           service worker (armazón sin conexión, HTML red primero)
    vendor/         jspdf y exceljs (se cargan solo al exportar)

## Correr en local

    cd punch-list-app
    python3 -m http.server 8124
    # abrir http://127.0.0.1:8124/

## Datos

`localStorage`, llave `guindi.punchlist.v1`:

    {projects:[{id,name,sub,areas:[{g,a}]}],
     items:[{id,proj,sem,g,area,desc,contr,ini,fin,est,com,ts}]}

`ini`/`fin` son 'YYYY-MM-DD'. El proyecto activo va en `guindi.punchlist.proj` y la
última área usada de cada proyecto en `guindi.punchlist.area` (`{idProyecto:{g,a}}`).

Como los datos viven en el teléfono, el respaldo es el .json: el Excel y el PDF son
copias para ver y compartir, no regresan los datos a la app.

Formato del respaldo (`respaldo-punch-list-AAAA-MM-DD.json`):

    {app:'guindi-punchlist', version:1, exportado:'<ISO>', proyectoActivo:'<id>',
     proyectos:[{id,name,sub,areas:[{g,a}]}],
     detalles:[{id,proyecto,ts,semana,grupo,area,descripcion,contratista,
                inicio,termino,estatus,comentario}]}

El importador también acepta el volcado crudo de `localStorage`
(`{projects:[...],items:[...]}`) y valida: nombres de estatus fuera de la lista caen a
PENDIENTE, fechas mal formadas se descartan, detalles sin proyecto se asignan al primero.

## Ramas

- `master`: versión probada que se le mostró a José (arrancaba con Ventanas B-301 y
  datos de prueba capturados por interfaz, no dentro del código).
- `publicar`: lo que se publicaría. Arranca vacía, plantilla de B-301 opcional y
  respaldo .json.

## Pendientes conocidos

- Publicar (Render) cuando el usuario lo autorice.
- Puentes con la app de reportes (fuera de alcance por ahora).
- Terrazas de B-301: no se cargaron porque sus nombres no vienen en la lámina.
