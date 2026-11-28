# Idiomas publicados del visor Taniuk

El visor consulta `lista.json` desde el repositorio público. Cada registro apunta a un paquete JSON compatible con `catalogo-lenguas-interfaz`.

Ejemplo de entrada:

```json
{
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
5. Se publica el cambio en la rama que sirve GitHub Pages. El visor muestra el idioma en «Idiomas publicados en GitHub» y permite instalarlo localmente.

No agregues propuestas pendientes al índice público. `lista.json` empieza vacío hasta que haya traducciones revisadas.
