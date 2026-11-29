# Mejoras de interfaz, ayuda y tutorial — versión 1.3.4

## Alcance de esta actualización

Esta versión mejora la administración desde Google Sheets. Reorganiza el menú, convierte el panel en un tablero con grupos desplegables, añade un tutorial general y muestra una nota contextual la primera vez que cada persona utiliza una función cubierta por la guía. También incorpora un diagnóstico estructural de solo lectura y un gestor de visibilidad individual de pestañas.

La actualización no modifica el visor público (`index.html`, `sw.js`, textos del visor), los endpoints (`doGet` y `doPost`), la forma de los JSON publicados ni el modelo de tablas.

## Cambios realizados

### Menú principal

- En catálogos nuevos o copias sin identidad, **Primeros pasos** permanece como primera opción. En catálogos configurados, **Panel de control** y **Tutorial y ayuda** quedan al inicio.
- **Trabajo con el catálogo** agrupa edición, propuestas, medios, pendientes, estados e informe de cobertura.
- **Colaboración** agrupa compartir la app, hojas de apoyo, importación, intercambio, copias de trabajo, avisos y constancias.
- **Publicación y visor** separa publicar contenido, configurar la conexión y reconstruir la publicación.
- **Configurar** reúne lenguas, equipo, voces, fuentes, atajos, tipos de relación, datos del catálogo e idioma de menús.
- **Mantenimiento** ofrece primero el diagnóstico de solo lectura y el gestor de pestañas; después deja las operaciones que pueden modificar el libro.

### Panel

El panel conserva el resumen del catálogo y los avisos existentes, pero ordena los accesos en secciones desplegables. Incluye enlaces a tutorial, asistente inicial, diagnóstico y administración de pestañas. Se incorporan accesos que antes estaban solo en el menú, como voces, fuentes, avisos, constancias, copias de trabajo y conexión del visor.

### Tutorial y notas de primera visita

- El tutorial general se abre desde **💠 CATÁLOGO → Tutorial y ayuda** y desde el panel.
- Está organizado como recorrido básico y referencia por función.
- La primera vez que una persona entra a una función incluida, aparece una nota breve con su propósito, precauciones y siguiente paso.
- La bienvenida y las notas ya mostradas se registran en `PropertiesService.getUserProperties()`, con una clave por archivo y por usuario. No se escriben en `CONFIGURACION`, `TEXTOS` ni en ninguna tabla de AppSheet.
- Las nuevas cadenas se incorporan al diccionario administrativo `T_ES`. El mecanismo existente `_sincronizarTextos` las ofrece en `TEXTOS` para traducción, sin crear columnas operativas.

### Diagnóstico de estructura

`diagnosticoEstructuraDatos()` compara las pestañas y encabezados existentes con `_esquema()`; contempla alias y no trata como obligatorias las columnas `optIn` omitidas intencionalmente en hojas con datos. Informa las hojas auxiliares y pestañas adicionales, pero no las modifica.

### Administración de pestañas

`uiGestionHojas()` permite mostrar u ocultar cada pestaña por separado. Solo utiliza `showSheet()` y `hideSheet()`. Impide ocultar la última pestaña visible. No borra hojas, no cambia celdas, no modifica encabezados ni altera permisos.

### Etiquetas corregidas

- «Informe de cobertura de imágenes» describe el reporte, sin sugerir que sea una galería de edición.
- «Crear respaldo XLSX en Drive» describe que el archivo se genera en la carpeta RESPALDOS.
- «Reconstruir la publicación del visor» distingue la limpieza de caché de la publicación ordinaria.
- «Completar estructura y publicar» refleja el alcance real de la rutina de reparación.
- «Diagnóstico de estructura» es una comprobación separada y no destructiva.

## Contrato de compatibilidad preservado

En esta actualización no se modificaron los siguientes elementos:

- `CONFIG.SHEETS`, `CONFIG.COLS`, `CONFIG.VISTAS` ni `CONFIG.COLUMNAS_PRIVADAS`.
- `CONFIG.VERSION`, `VERSION_ESTRUCTURA`, `_esquema()` y las listas de columnas esperadas.
- Nombres y orden de encabezados, claves (`id_*`), referencias entre tablas, enums y valores de estado.
- Funciones de lectura/escritura de datos `_tabla`, `_agregar` y `_actualizar`.
- Puntos de entrada `doGet(e)` y `doPost(e)`, sus parámetros, autenticación y respuestas.
- El manifiesto, el snapshot, las claves de publicación y la estructura JSON que consume el visor.
- Nombres de vistas y tablas existentes en AppSheet, así como los campos que usan las expresiones de permisos.

No se agregaron columnas a hojas existentes ni se modificaron fórmulas o vistas de AppSheet. Tampoco se modificó el código del visor. Los nuevos datos de tutorial se guardan en propiedades de usuario, fuera de la hoja.

## Precaución sobre operaciones que ya existían

Esta actualización no cambia el comportamiento interno de las operaciones de mantenimiento ya presentes. En particular:

1. **Completar estructura y publicar** ejecuta `asegurarEstructura`, activa o reemplaza el disparador horario y publica. `asegurarEstructura` puede crear hojas y añadir columnas ausentes al final. Ejecuta antes el diagnóstico y crea un respaldo. Si se agregan columnas a tablas conectadas, revisa AppSheet y regenera la estructura de la tabla; valida las fórmulas y vistas afectadas.
2. **Modo de captura** es opcional y puede agregar `texto_captura` a `TRADUCCIONES`. No lo actives sin preparar el cambio correspondiente en AppSheet.
3. **Limpiar o recuperar datos** debe ejecutarse únicamente después de revisar la vista previa, el alcance y el respaldo.
4. **Reconstruir la publicación** es para resolver cachés o publicaciones desactualizadas; no es una reparación de datos.
5. **Administrar visibilidad** solo muestra u oculta pestañas. No es un sustituto de reparar ni limpiar.

## Instalación

1. Haz una copia de seguridad del archivo de Apps Script y de la hoja del catálogo.
2. Sustituye el contenido de `Codigo.gs` por el de esta versión y guarda.
3. Recarga la hoja para reconstruir el menú.
4. Abre **Panel de control** y recorre **Tutorial y ayuda**.
5. Ejecuta el **Diagnóstico de estructura**. No ejecutes la reparación si no hay una razón concreta.
6. Comprueba la captura en AppSheet y la consulta en el visor con registros de prueba antes de volver a trabajar con el catálogo real.

No es necesario regenerar AppSheet solo por instalar esta actualización: no añade ni cambia columnas. La regeneración solo será necesaria si se ejecutan por separado operaciones que agreguen columnas, o si AppSheet detecta cambios por otras causas.

## Pruebas locales

- Verificación de sintaxis de `Codigo.gs` con Node.js.
- Verificación estática de que los bloques del contrato (configuración, esquema, `doGet` y `doPost`) coinciden con la versión 1.3.3.
- Verificación de que todas las funciones referidas en el menú y el panel existen.
- Verificación de claves de ayuda, correspondencia con notas y ausencia de cambios al esquema.
- Ejecución de pruebas de integración de relaciones, edición, propuestas, limpieza, replicación, audio y primera visita/tutorial.
- Prueba local específica de la bienvenida, notas contextuales, tutorial, diagnóstico de solo lectura y visibilidad individual de pestañas.
- Pruebas estáticas de alcance de la interfaz, GitHub, traducción local y compatibilidad contractual.

Las pruebas locales no sustituyen una prueba real en una copia de Google Sheets, una app de AppSheet y una implementación del visor. No se afirma que esos tres servicios hayan sido conectados o probados desde este entorno.

### Incidencias conocidas de la batería

- `prueba_propuestas.js` conserva un único resultado fallido en la comprobación de «aviso automático de novedades». La misma comprobación falla al ejecutarse contra el código original 1.3.3; por tanto, es una incidencia anterior y ajena a esta actualización de interfaz. No cambié el flujo de avisos para evitar mezclar una modificación de negocio con el trabajo de compatibilidad.
- No se ejecutó `prueba_visor_instalable.js`: este entorno no tiene instalado el paquete de Node.js `playwright` que requiere esa prueba. El visor y el service worker no se modificaron; sus archivos coinciden byte por byte con la versión recibida.

### Ejecutar las pruebas de Apps Script en el simulador

Las pruebas que dependen del simulador requieren cargar primero `pruebas/simulador_gas.js` con `Codigo.gs` y, después, el archivo de prueba. Se pueden ejecutar mediante un pequeño lanzador de Node.js; no deben invocarse como pruebas independientes. Las pruebas del visor que requieren navegador se ejecutan aparte con el servidor local descrito en el repositorio.


## Corrección posterior — sustitución de textos en diálogos

Se corrigió `_tScript()`: la expresión regular para los marcadores `{nombre}` necesitaba conservar las barras invertidas al estar dentro de una plantilla literal. La versión previa generaba un patrón incorrecto en el HTML y por eso algunos diálogos mostraban los marcadores sin sustituir. La corrección afecta la presentación de parámetros y mensajes, no los datos ni las operaciones de limpieza.

## Aclaración sobre la limpieza y la preparación de plantillas

El núcleo de limpieza se conservó sin cambios respecto de la versión de referencia: `HOJAS_LIMPIABLES`, `uiLimpiar`, `_planLimpieza`, `limpiezaVista`, `limpiezaAplicar`, restauración e identidad. La corrección 1.3.4 Hotfix 2 se limita al reemplazo de marcadores en `_tScript`, que comparten los diálogos administrativos. Para crear una plantilla reutilizable y conocer qué conserva y elimina cada casilla, consulta `NOTA_CORRECCION_LIMPIEZA_HOTFIX2.md`.
