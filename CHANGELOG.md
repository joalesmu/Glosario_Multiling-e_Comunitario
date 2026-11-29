## Visor 1.3.4 — accesos al ecosistema Taniuk

- Se incorpora un acceso directo para copiar la aplicación de captura desde AppSheet.
- Se habilita el enlace a Taniuk Lab y se conserva el acceso a Vírgula.
- Los tres enlaces se agrupan en una sección accesible y adaptable a pantallas pequeñas, ubicada al final del visor.
- Las etiquetas y el nombre accesible de la sección forman parte de los textos traducibles del visor.
- Se actualiza la versión visible del visor y la caché del service worker a 1.3.4.

## Corrección hotfix 1 — 29 de noviembre de 2026

- Corregida la expresión regular de sustitución de parámetros en `_tScript()`. Al estar dentro de una plantilla JavaScript, las barras invertidas del patrón anterior se interpretaban antes de generar el HTML.
- Esto provocaba que los diálogos mostraran marcadores literales como `{palabra}`, `{archivo}`, `{n}` y `{m}`. En el formulario de limpieza también ocultaba el mensaje de error real.
- La corrección restaura la interpolación en todos los diálogos que comparten `_tScript()`, incluido limpieza, errores, tutoriales y ventanas de configuración.
- No se cambian tablas, columnas, datos, identificadores, permisos, vistas de AppSheet ni el contrato del visor/API.

# 1.3.4 — Interfaz, tutorial y mantenimiento seguro

- Menú reorganizado por flujo de trabajo.
- Panel administrativo con secciones desplegables y accesos completos.
- En copias nuevas, «Primeros pasos» permanece como primera opción del menú.
- Tutorial general paso a paso y notas contextuales de primera visita por persona y catálogo.
- Diagnóstico de estructura de solo lectura.
- Gestor individual de visibilidad de pestañas, sin modificar datos.
- Etiquetas más precisas para publicación, respaldo e informes.
- Sin cambios en columnas, claves, referencias, enums, endpoints, JSON del visor o configuración de AppSheet.

## 1.3.3 — Preparación segura de plantillas para compartir AppSheet

- Se añade **Colaborar → Compartir app sin catálogo** para generar una hoja plantilla independiente desde un catálogo configurado.
- La nueva hoja conserva la estructura, encabezados, validaciones y formato, pero elimina datos léxicos, registros personales, equipo, historial, avisos, credenciales, URLs, carpetas y el código de AppSheet del catálogo original.
- Se pueden conservar los nombres y códigos de las lenguas y los atajos de escritura; las carpetas y referencias de audio/vídeo se eliminan siempre.
- El acceso a la hoja vacía por enlace se puede activar como lector; si la organización lo impide, la hoja permanece privada y el mensaje lo indica.
- Se documenta el flujo correcto de copia de AppSheet: crear primero una copia de la app, conectarla a la hoja plantilla vacía, comprobar que no apunte al catálogo real y compartirla con permiso **View definition**. La comunidad receptora copia la app con **Copy data** para que AppSheet cree su propia hoja.
- La creación de la plantilla no modifica el catálogo original y, si el saneamiento falla, la copia parcial se envía a la papelera.
- `VERSION_ESTRUCTURA` permanece en 1.3 porque no cambian las columnas del catálogo.

## 1.3.2 — Integridad del flujo de traducción comunitaria

- La importación administrativa restringe los paquetes `alcance: visor` al inventario `T_VISOR`; una propuesta del visor ya no puede sobrescribir cadenas administrativas de `TEXTOS`.
- Apps Script vuelve a comprobar las variables entre llaves antes de guardar cualquier propuesta importada. Los textos incompatibles se omiten y se reportan en la vista previa.
- Las propuestas `alcance: visor` pueden completar metadatos vacíos, pero no sobrescriben créditos, aval, licencia ni otros metadatos ya registrados para ese idioma.
- El importador CSV recupera la clave mediante el texto español cuando la quinta columna `clave` está presente pero vacía, como puede ocurrir al reexportar el archivo desde Excel o Sheets; si la frase corresponde a varias claves, no adivina y la señala como desconocida.
- Las filas de metadatos del CSV mantienen las cinco columnas, incluida la columna técnica `clave` vacía.
- El índice de GitHub queda versionado como `catalogo-lenguas-interfaz-lista`; el visor elimina duplicados y comprueba formato, código y versión de cada paquete antes de instalarlo.
- Se amplían las pruebas de compatibilidad con CSV de cinco columnas, columna `clave` vacía y plantillas anteriores de cuatro columnas.

## 1.3.1 — Traducción comunitaria desde GitHub

- El selector de idioma de menús consulta `idiomas/lista.json` en el repositorio oficial y permite instalar o actualizar paquetes locales.
- Se muestra avance de traducción y versión publicada; si no hay red, las traducciones instaladas siguen disponibles.
- La plantilla CSV muestra ahora la frase original en español y conserva el identificador interno en una quinta columna `clave`, manteniendo las cuatro columnas de Vírgula.
- Se mantiene compatibilidad de importación con plantillas Taniuk anteriores de cuatro columnas.
- Las nuevas cadenas de interfaz se añaden a `T_VISOR` para su sincronización con la hoja `TEXTOS`.

# Cambios

## 1.3 — noviembre de 2026

### Al actualizar desde la 1.2
1. Reemplaza `Codigo.gs`, guarda y publica una **nueva versión de la implementación existente**.
2. En la hoja, ejecuta **🔧 Mantenimiento → 🧩 Revisar y reparar el catálogo** para sincronizar las nuevas claves de la hoja `TEXTOS`. No se agrega ni se elimina ninguna hoja del catálogo.
3. Reemplaza `index.html` y `sw.js` en el alojamiento del visor. El nuevo service worker retira las cachés anteriores `visor-*` y `taniuk-*`.

### Visor
- **Traducción comunitaria de la interfaz:** desde 🌐 Idioma de los menús se puede descargar una plantilla CSV con las cadenas del visor, partir de una traducción instalada o publicada, abrir un CSV trabajado fuera de línea, completar metadatos, buscar textos, consultar el avance y revisar variables.
- **Prueba temporal:** permite ver la propuesta en el visor sin instalarla ni cambiar el idioma elegido. Al terminar, se restaura el idioma anterior.
- **Instalación local:** el paquete se instala en el dispositivo con el formato existente `catalogo-lenguas-interfaz`; los borradores CSV se conservan localmente.
- **Compartir para revisión:** el botón «Enviar propuesta» descarga el JSON compatible y abre una solicitud en el repositorio para adjuntarlo; también se puede entregar directamente a quien administra el catálogo. El equipo revisa la propuesta y decide si la incorpora a `TEXTOS` y la publica. El paquete indica `alcance: visor` para que el informe de importación no cuente como pendientes las cadenas administrativas que no forman parte de esta plantilla.
- Las nuevas plantillas mantienen las columnas `texto_original`, `traduccion`, `donde_aparece` y `notas`, y los metadatos comunitarios de Vírgula.
- Se valida que las variables entre llaves coincidan antes de probar o instalar. Los textos que aún no se traducen conservan el idioma de respaldo.
- Se mantiene la separación entre el idioma de la interfaz y las lenguas del vocabulario.
- La hoja `TEXTOS` incorpora filas reservadas para conservar nombre en español, variante, formato regional, traductores, aval, licencia, contacto y versión de cada traducción.

---


Cada versión indica qué cambió para quien usa el catálogo y qué debe hacer quien lo actualiza.
Números de versión: `CONFIG.VERSION` en `Codigo.gs`, `VERSION_VISOR` en el visor y `VERSION_ESTRUCTURA` (hojas y columnas).

---

## 1.2 — octubre de 2026

### Al actualizar desde la 1.1
1. Pega el `Codigo.gs` nuevo en Apps Script, guarda y publica una **nueva versión** de la implementación existente.
2. Sube a tu alojamiento `index.html`, `manifest.webmanifest`, `sw.js` y la carpeta `iconos/` (los cuatro van juntos: sin ellos el visor no se puede instalar).
3. Nada más: el visor pasa solo la copia del catálogo guardada al nuevo almacenamiento.

### Visor
- **Instalable como app** (Android, iPhone y iPad, Windows y Mac): ícono propio (la vírgula de Vírgula, en verde), abre al instante y sin internet con lo último guardado. Avisa cuando hay versión nueva y se actualiza con un toque (nunca durante una actividad). En iPhone, el botón ⬇️ explica cómo agregarlo a la pantalla de inicio.
- **Copia del catálogo en IndexedDB** en lugar de localStorage: caben catálogos grandes y varios catálogos en el mismo aparato. La copia anterior se migra sola.
- **📈 Mi progreso**, solo en el aparato: palabras vistas y escuchadas, ⭐ favoritas, palabras aprendidas en el repaso, partidas y aciertos, días de práctica.
- **Perfiles locales** con apodo y dibujo (nunca el nombre real) para aparatos compartidos; el repaso con tarjetas también va por perfil. El docente revisa el avance en el propio aparato, perfil por perfil.
- **Compartir solo si la persona quiere:** resumen sin nombres por el menú de compartir del aparato, o una copia del progreso para pasarla a otro aparato. Nada se envía automáticamente.
- Cada catálogo guarda su progreso por separado.
- **En la app instalada:** la vista para imprimir se abre dentro de la misma app (las ventanas nuevas pueden fallar en apps instaladas, sobre todo en iPhone); en el navegador, si se bloquean las ventanas emergentes, también. El botón «atrás» del teléfono cierra la ventana o la vista abierta en lugar de salir del visor. Los avisos sobre dónde se guardan las actividades y el progreso se adaptan a si el visor está instalado o en el navegador.
- **Catálogos recientes** (🔌) muestran el nombre de cada catálogo, sus lenguas, la última vez que se abrió y si tiene clave 🔑; con más de cinco aparece un buscador. Los que se agregaron sin nombre lo toman de su copia guardada. Se recuerdan hasta 40.
- **🔌 Cambiar de catálogo** acepta el enlace de invitación completo (con dirección y clave), pegado o con «📋 Pegar enlace». Útil en la app instalada, sobre todo en iPhone, donde los enlaces suelen abrirse en Safari.

### Hoja del catálogo

### Hoja del catálogo
- **📥 Traer audios en lote** (🖼️ Imágenes y sonidos): de una carpeta de Drive o de un .zip, cada audio va a la traducción cuyo texto coincide con el nombre del archivo, en la lengua elegida. Aplica los atajos, ignora «(1)», «_2», fechas de grabadora y lo que va después de «__», junta las dos calidades (.m4a/.ogg de consulta y .wav/.flac de archivo) y separa lo que coincide, lo dudoso, lo que ya tiene audio y lo que no coincide. Todo entra en revisión; nada se publica hasta aceptarlo.

---

## 1.1 — octubre de 2026

Primera versión publicada como modelo para replicar. Desde esta versión el programa se distribuye bajo **AGPL-3.0** con los términos adicionales de [NOTICE.md](NOTICE.md); las versiones anteriores se publicaron bajo MIT.

### Al actualizar desde una versión anterior
1. Pega el `Codigo.gs` nuevo en Apps Script y guarda.
2. **Implementar → Gestionar implementaciones → ✏️ → Versión: Nueva versión → Implementar** (no una implementación nueva: cambiaría la dirección).
3. En la hoja: **🔧 Mantenimiento → 🧩 Revisar y reparar el catálogo**. Registra el ID de la hoja (hazlo **antes** de copiarla para hacer una plantilla) y crea las hojas `PROPUESTAS`, `IMAGENES` y `TIPOS_RELACION`, y las columnas `descripcion` (TRADUCCIONES), `imagen_alt` e `imagenes_max` (PALABRAS).
4. En AppSheet: **Regenerate structure** en las tablas que cambiaron (ver [docs/APPSHEET.md](docs/APPSHEET.md)).
5. Reemplaza `index.html` en tu alojamiento.
6. Las propuestas desde el visor vienen **apagadas**: actívalas en **🔗 Visor: conexión y mantenimiento → 📥 Participación** cuando el equipo esté listo para revisarlas.

### Hoja del catálogo
- **Relaciones entre palabras** con vocabulario propio (🕸️ Tipos de relación): sinónimo, antónimo, tipo de, parte de, variante de, deriva de y los que defina la comunidad. Se publican en el visor y se exportan a grafos (SKOS, GraphML, CSV).
- **Descripciones en la lengua** (opcionales) en TRADUCCIONES, editables desde ✏️ Editar palabras, con plantilla de importación por lengua.
- **📥 Propuestas de la comunidad:** revisar palabras, descripciones, correcciones, variantes, imágenes y fotos de hojas que llegan desde el visor; aceptar, sumar, transcribir o no incluir, con respuesta para quien propuso y crédito con su consentimiento.
- **Galerías:** varias imágenes por palabra (hoja IMAGENES), una principal, texto alternativo y un máximo por palabra que decide el equipo.
- **📥 Participación:** quién puede proponer (todos o con clave), límites diarios, criterios de revisión, reconocimiento público de quienes aportan y avisos de novedades.
- **📜 Constancia de colaboración** imprimible, con firmantes que define el equipo.
- **Leyenda** que aparece en el pie de los materiales impresos.
- Aviso en el panel cuando falta la dirección del visor, el correo de contacto o hay poco espacio en Drive.
- Diagnóstico claro cuando la dirección del visor no responde como catálogo.
- **Copias con identidad propia:** cada hoja guarda su ID (`CONFIGURACION.ID_HOJA`). Una copia (Archivo → Hacer una copia, o «Copiar app» de AppSheet con datos) se reconoce sola y, la primera vez que el programa trabaja en ella, recibe código de catálogo y clave nuevos, olvida la dirección, las carpetas, la app, los ajustes del visor, la publicación y el directorio de voces del original, deja como administrador a quien la copió y desactiva (sin borrar) el equipo heredado. Nunca publica en el archivo del original. Las copias de trabajo quedan excluidas.
- **Plantilla para compartir:** «Dejar en blanco» tiene la opción «Preparar como plantilla para compartir» (sin nombre, contacto, claves ni equipo; no publica). Cada copia de la plantilla se vuelve un catálogo propio al abrir 🚀 Primeros pasos.
- 🚀 Primeros pasos aparece primero en el menú en una copia o una plantilla, avisa de dónde viene la hoja y no obliga a escribir lenguas si la hoja ya las trae.
- Quien es dueño de la hoja siempre puede administrar.
- Textos más claros sobre los atajos: funcionan desde la app sin configurar nada; el modo captura queda como opción avanzada (🧷 Conservar lo que se escribe).
- «Dejar en blanco» (🧹 Limpiar o recuperar datos) también vacía propuestas, galerías, avisos y copias de trabajo heredadas.

### Visor
- **Recursos para imprimir**, con hoja del estudiante y del docente, versiones A·B·C, código para regenerar cada hoja, pistas configurables (imagen, otra lengua, descripción, palabra, pista propia o espacio en blanco) y ajustes de impresión (papel, márgenes, blanco y negro, letra grande o escolar, minúsculas o MAYÚSCULAS):
  sopa de letras, crucigrama (con niveles para grupos multigrado), ordena las letras, Basta, memorama recortable con reverso, «Pregunta en casa» con QR y guía para el docente, hoja de recolección, ¿con qué letra empieza?, cuenta las sílabas, arma con sílabas, hoja de trazo, «Escucha y señala» con QR al audio, glosario de la unidad y lista de cotejo en blanco.
- Lotería impresa con espacio para un verso y con los mismos ajustes de impresión.
- **Selección de palabras:** al azar, por categorías o desde **Mis listas**; filtros por largo, con audio y **solo con las letras que el grupo ya conoce**.
- **📂 Mis actividades:** se guardan en el dispositivo, se respaldan en archivo y se comparten por enlace; sin cuentas.
- **Proponer** desde el visor (palabras, descripción, corrección, variante, imagen, fotos de hojas), con cola sin conexión, código para consultar el estado y retirar, y el correo siempre como alternativa. **🤝 Dónde ayudar** muestra lo que falta.
- Fichas con galería, descripción y palabras relacionadas; búsqueda también en las descripciones.
- Nuevas actividades en pantalla: ¿Qué es? (con descripciones) y ¿Con qué letra empieza?
- Sopa de letras con palabras cruzadas y tres niveles.
- **📥 Llevar sin conexión** también guarda imágenes y audios.
- Crédito de autoría y enlace al código en el pie y en «Sobre el visor».

### Base del sistema (también desde la 1.0)
- Funciona en una hoja en blanco: **🚀 Primeros pasos** crea hojas, columnas, carpetas por lengua, atajos y ajustes; la estructura se repara sola (agrega lo que falta, nunca borra ni reordena).
- **Panel de control** con estado del catálogo, lenguas, ajustes, contacto, estados, atajos de escritura, publicación, intercambio, respaldo y reparación.
- **Atajos de escritura** por lengua («buscar y reemplazar» permanente, p. ej. `+` → `ɨ`) que se aplican solos cada hora, sin cambiar nada en la app; modo captura opcional (`texto_captura` → `texto`).
- **Estados** Borrador, En revisión, Publicado y Retirado; solo lo publicado sale. Marca «usar en juegos» por palabra.
- **Equipo** (administradores y capturistas) que AppSheet lee para dar permisos.
- **Voces, fuentes, autorizaciones y comunidades:** cada audio con quién habla, de dónde y su consentimiento; cada texto con su fuente y sus permisos.
- **Publicación previa** en Drive con caché y manifiesto; la API nunca entrega datos internos.
- **Intercambio entre comunidades** sin duplicados y **exportación a grafos** (N-Triples OntoLex/SKOS, CSV para Neo4j y Apache AGE, GraphML).
- **Copias de trabajo**, limpieza con vista previa y respaldo, palabras que se escriben igual, menús en varios idiomas.
- **Visor:** mantenimiento («congelar» o «cerrar»), clave del equipo, avisos, lotería en línea, modo oscuro y alto contraste.

### Estructura (`VERSION_ESTRUCTURA` 1.3)
Hojas nuevas: `TIPOS_RELACION`, `PROPUESTAS`, `IMAGENES`. Columnas nuevas: `TRADUCCIONES.descripcion`, `PALABRAS.imagen_alt`, `PALABRAS.imagenes_max`, `CONFIGURACION.ID_HOJA`, `CONFIGURACION.COPIA_DE`, `CONFIGURACION.PLANTILLA`. Ninguna columna se renombró ni se borró.

---

## 1.0 — 2025

Primera versión: hoja del catálogo trabajada con AppSheet y un visor web con búsqueda y juegos. Publicada bajo licencia MIT.

## 1.3.4 Hotfix 2

- Corrige la sustitución de marcadores de texto en los diálogos administrativos mediante reemplazo literal por clave.
- No cambia el núcleo de limpieza ni el esquema de datos.
- Documenta el procedimiento seguro para preparar una plantilla reutilizable.
