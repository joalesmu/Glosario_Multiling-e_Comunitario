# Idiomas publicados del visor Taniuk

El visor consulta este archivo desde la rama pública `main` del repositorio:

`https://raw.githubusercontent.com/joalesmu/Glosario_Multiling-e_Comunitario/main/idiomas/lista.json`

El índice usa el formato `catalogo-lenguas-interfaz-lista`. Cada entrada debe apuntar a un JSON de esta misma carpeta. El archivo JSON debe tener el mismo `codigo` y `version` que la entrada del índice.

Ejemplo de índice (solo ilustrativo; no publicar una traducción de ejemplo como real):

```json
{
  "formato": "catalogo-lenguas-interfaz-lista",
  "version": 1,
  "idiomas": [
    {
      "codigo": "en",
      "nombre": "English",
      "version": 1,
      "archivo": "en.json",
      "avance": 100
    }
  ]
}
```

El paquete `en.json` debe contener, como mínimo:

```json
{
  "formato": "catalogo-lenguas-interfaz",
  "alcance": "visor",
  "version": 1,
  "codigo": "en",
  "nombre": "English",
  "nombreEs": "Inglés",
  "variante": "",
  "locale": "en",
  "traductores": "Nombre de quien tradujo",
  "avala": "Comunidad o instancia que revisó",
  "licencia": "AGPL-3.0",
  "contacto": "",
  "textos": {
    "visor.explorar": "Explore"
  }
}
```

## Publicar una traducción revisada

1. La persona traductora descarga la plantilla CSV desde el visor, trabaja en su dispositivo, prueba la traducción y prepara el JSON.
2. Envía la propuesta desde el botón de contribución. El archivo JSON queda en Descargas y debe adjuntarse manualmente a la solicitud de GitHub.
3. El equipo revisa la propuesta, conserva los créditos y el aval comunitario, comprueba las variables entre llaves y aprueba el paquete.
4. Se coloca el JSON aprobado en esta carpeta y se agrega su entrada a `lista.json`.
5. Comprueba que `codigo` y `version` coincidan entre índice y paquete. Publica ambos en la misma actualización de la rama `main`.
6. El visor muestra el idioma en «Idiomas publicados en GitHub» y permite instalarlo localmente o actualizar una versión anterior.

No agregues propuestas pendientes al índice público. `lista.json` comienza vacío hasta que haya traducciones revisadas. El visor rechaza paquetes cuyo código, formato o versión no coincidan con la entrada del índice. Apps Script restringe las propuestas `alcance: visor` a las claves del inventario del visor y vuelve a validar las variables antes de escribir en `TEXTOS`; no sobrescribe metadatos comunitarios ya existentes.
