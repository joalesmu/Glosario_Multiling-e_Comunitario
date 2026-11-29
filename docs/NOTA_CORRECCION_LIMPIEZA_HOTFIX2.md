# Nota de corrección — 1.3.4 Hotfix 2

## Alcance exacto

Esta corrección cambia únicamente el auxiliar `_rell` que genera `_tScript()`, utilizado por los diálogos HTML de Apps Script para sustituir marcadores como `{archivo}`, `{n}`, `{palabra}` y `{m}`. La sustitución ahora se hace con `split/join` por clave, sin expresión regular.

No se modificaron `uiLimpiar`, `_planLimpieza`, `limpiezaVista`, `limpiezaAplicar`, `limpiezaRestaurarVista`, `limpiezaRestaurar`, `_identidadNueva`, `_planRestaurar` ni `HOJAS_LIMPIABLES`.

La sección de limpieza entre `const HOJAS_LIMPIABLES` y el comentario `// ── Exportar por lengua` es idéntica a la versión de referencia adjunta. El helper anterior `_tScript` también era idéntico en ambas versiones; por ello, el Hotfix 1 no había cambiado el punto que debía corregir. Esta versión sustituye realmente ese helper.

## Preparar la plantilla reutilizable

Para crear una plantilla a partir de un catálogo existente, el procedimiento recomendado es:

1. Conserva el catálogo original como archivo maestro. Haz una copia desde **Archivo → Hacer una copia** y trabaja exclusivamente sobre esa copia.
2. Abre la copia y entra a **CATÁLOGO → Mantenimiento → Limpiar datos y recuperar** (el nombre puede variar según el menú instalado).
3. Selecciona **Preparar una copia en blanco para otro catálogo**. Esta opción no debe ejecutarse en el archivo original.
4. En las opciones, conserva **las lenguas y sus letras** y **los atajos de escritura** si deseas que la plantilla ya incluya esos elementos. La opción de conservar lenguas conserva también las comunidades registradas.
5. Marca **Preparar como plantilla para compartir**. Esto retira también el equipo y los datos de identidad, contacto y presentación del catálogo.
6. Revisa la vista previa hoja por hoja. Confirma que las filas que se quitarán son las esperadas y escribe **BORRAR** únicamente después de verificar el alcance.
7. Al terminar, confirma que la hoja está marcada como plantilla, que no tiene identidad ni clave de catálogo, que el equipo quedó vacío y que las lenguas/atajos se conservaron según tu elección.
8. Para iniciar un catálogo nuevo, cada comunidad debe hacer una copia de esa plantilla y abrir la copia. Allí se configura su identidad, equipo, AppSheet y visor desde **Primeros pasos**.

### Qué conserva y qué elimina la opción de plantilla

- Elimina los registros operativos del catálogo, como palabras, traducciones, categorías, relaciones, propuestas, registros de medios y datos de trabajo; limpia también el historial, auditoría, avisos y copias de trabajo contemplados por el plan.
- Conserva `IDIOMAS` y `COMUNIDADES` cuando está marcada la casilla de conservar lenguas; conserva `REGLAS_ESCRITURA` cuando se conserva los atajos.
- Conserva la fuente técnica `FUENTE_EQUIPO`.
- Vacía el equipo cuando se marca la preparación como plantilla.
- Limpia la identidad, claves, URLs, vínculos a AppSheet y referencias de carpetas configuradas para el catálogo; también vacía las referencias de carpetas de audios/vídeos por lengua.
- No elimina archivos de Drive (audios, imágenes ni vídeos) ni carpetas físicas. El respaldo se crea antes del borrado en `RESPALDOS` y contiene las filas afectadas y, cuando corresponde, la configuración y las referencias de carpetas necesarias para recuperación.

El respaldo de limpieza no sustituye una copia íntegra del archivo: es un respaldo de las filas que se quitarán y algunos datos de configuración. Mantén la copia maestra independiente.

## Pruebas de la corrección

- Marcadores `{archivo}`, `{n}`, `{palabra}` y `{m}` sustituidos correctamente.
- Sustitución segura de valores con caracteres HTML en los textos que se insertan mediante `th()`.
- Comprobación de que la sección de limpieza permanece sin cambios respecto de la referencia adjunta.
- Verificación de sintaxis de `Codigo.gs`.
