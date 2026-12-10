# Sistema de visualización de la Colección de Discos

La web muestra la colección de vinilos, recomendaciones diarias, fichas de discos y estadísticas. Google Sheets es la fuente del catálogo. Apps Script lee la planilla y sirve la interfaz. Google Sites incrusta la app publicada. Discogs aporta portadas, datos de edición y créditos de artista.

- [Sitio en Google Sites](https://sites.google.com/view/discoschecho/p%C3%A1gina-principal)
- [Proyecto de Apps Script](https://script.google.com/home/projects/1ELYWi3H7rFaSVnEh2sTcPo2sT4Tahhm1L_olOyUudmJQExeP8xrRE8Nh)
- [Planilla Colecciones — Curaduría](https://docs.google.com/spreadsheets/d/1aVTYW8cXcXxFGIatcpSpBlpods2pV_mrRnYo-CEV2m8/edit)

## Retomar y publicar

1. Usá Node.js y `clasp`. El flujo local está verificado con Node.js 22 y `clasp` 3.4.1. Si hace falta instalar `clasp`, ejecutá `npm install -g @google/clasp@3.4.1`.
2. Si cambiaste de máquina o de cuenta, ejecutá `clasp login` con la cuenta que administra el proyecto y tiene acceso a la planilla. Si la API está desactivada, habilitala en la [configuración de Apps Script](https://script.google.com/home/usersettings).
3. Revisá qué archivos hay en tu copia local y qué implementación va a recibirlos.

   ```sh
   git status --short
   node deploy.mjs --dry-run
   ```

4. Publicá con `node deploy.mjs`. El comando sube los archivos locales de Apps Script, incluidos los cambios sin commit, crea una versión y actualiza la implementación existente. Conserva la URL `/exec` que usa Google Sites.

`.clasp.json` apunta al proyecto remoto. Si hay varias implementaciones versionadas, consultá `clasp list-deployments` y usá `node deploy.mjs --deployment-id ID_DE_IMPLEMENTACION`. Si `clasp` omite la subida por un cambio intencional en `appsscript.json`, repetí el comando con `--force-manifest`.

Para probar antes de publicar, `clasp push` sube el código de desarrollo. Abrí la URL `/dev` desde **Implementar → Implementaciones de prueba**. Esa URL usa el código más reciente y requiere acceso de edición al proyecto. La app de prueba lee y escribe en la planilla configurada en `CONFIG.SPREADSHEET_ID`, igual que `/exec`.

Para volver a una versión publicada anterior, revisá `clasp list-versions` y ejecutá `clasp update-deployment ID_DE_IMPLEMENTACION -V NUMERO_DE_VERSION`. También podés seleccionar la versión desde **Implementar → Administrar implementaciones**. [Guía de implementaciones de Apps Script](https://developers.google.com/apps-script/concepts/deployments)

## Dónde cambiar cada cosa

| Archivo | Qué contiene |
| --- | --- |
| [`Code.js`](Code.js) | Lectura de Sheets, normalización de artistas, estadísticas, recomendaciones, caché y sincronización con Discogs. |
| [`StudioDiscography.js`](StudioDiscography.js) | Discografías de estudio de referencia, preparación de la hoja editable y cotejo con la colección. |
| [`MusicBrainz.js`](MusicBrainz.js) | Búsqueda de identificadores, importación de propuestas y aplicación al catálogo de estudio. |
| [`Index.html`](Index.html) | Estructura de la página. Apps Script incluye acá el JavaScript y los estilos. |
| [`JavaScript.html`](JavaScript.html) | Carga con `google.script.run`, selector, filtros, galería, fichas y renderizado. |
| [`Stylesheet.html`](Stylesheet.html) | Estilos de la interfaz y adaptación a pantallas chicas. |
| [`appsscript.json`](appsscript.json) | Configuración de Apps Script. Usa V8, el huso horario de Buenos Aires y permisos de Sheets y consultas HTTP. El manifiesto configura la app para ejecutarse como quien despliega y con acceso `MYSELF`. |
| [`deploy.mjs`](deploy.mjs) | Publicación local con `clasp`. |

La interfaz se prueba en Apps Script porque llama al servidor mediante `google.script.run`, que está disponible en las páginas de su servicio HTML. [Comunicación entre la interfaz y Apps Script](https://developers.google.com/apps-script/guides/html/communication)

## Cómo cargar la planilla

| Hoja | Para qué se usa |
| --- | --- |
| `Vinilos` | Una fila por copia. `Id` identifica la copia. `Título` y `Artista` determinan si la fila entra en la web. `Coleccion` o `Colección` alimenta el selector, `Origen` se lee por separado y `Estado = Canjeado` excluye la copia. |
| `Artistas` | Catálogo de nombres y países. `Artista (Clave)` es el nombre visible. `Artista (Vista) - No Ordenado` es el valor del desplegable y la clave alfabética, o *File Under*. `País Artista` se usa para calcular `Origen`. |
| `Artistas-Alfabético` | Vista ordenada que alimenta el desplegable de `Artista` en `Vinilos`. Cargá o corregí los nombres en `Artistas`. |
| `Discografía de estudio` | Lista editable de álbumes de estudio por artista. El modal y las estadísticas la usan para mostrar cuántos álbumes de referencia están en la colección seleccionada. |
| `Álbumes por edición` | Relaciones confirmadas entre una edición de Discogs y los álbumes de estudio completos que incluye. |
| `Registro MusicBrainz` | Confirmación de artistas y revisión de los álbumes propuestos, con sus fuentes, decisiones y lotes de importación. |
| `Recomendaciones Web` | Historial que genera la app por fecha y colección. `Id Vinilo` lo vincula con `Vinilos`. |
| `Discogs Pendientes` | Candidatos de edición para revisar antes de pegar un enlace en `Vinilos`. |

Para buscar artistas por apellido o por el nombre de la banda, cargá, por ejemplo, `Charly Garcia` como clave y `Garcia, Charly` como vista. Para una banda, usá `The Beatles` y `Beatles, The`. La web muestra los nombres naturales y ordena por la vista alfabética. Si falta esa vista, usa el nombre de la clave.

Para una colaboración, elegí varios artistas en el desplegable. Sheets guarda los nombres con comas entre comillas, como `"McCartney, Paul", Wings`. La web conserva esos nombres completos, ordena el disco por el primer artista acreditado y permite filtrarlo por cualquiera de ellos. Las filas antiguas con `Apellido - Nombre` también se interpretan.

El selector de la web se arma con las colecciones de las copias activas. El navegador recuerda la última selección. Si la selección guardada ya no existe, se usa `Checho` cuando está disponible, o la primera colección disponible. **Todos** reúne todas las copias activas.

## Álbumes de estudio

La referencia inicial cubre ABBA, Dire Straits y Soda Stereo. Para ampliarla, ejecutá `setupStudioDiscography` desde Apps Script. Crea la hoja `Discografía de estudio` y carga las listas iniciales. A partir de ahí, la hoja pasa a ser la fuente de las comparaciones.

- Agregá una fila por álbum de estudio del artista, incluidos los que todavía no tenés. Usá el nombre de `Artista (Clave)` y completá `Título`, `Año Lanzamiento` con el año original y `Fuente` con la discografía de referencia. Incluí únicamente los títulos que quieras contar como parte de ese canon.
- Si un título está escrito de otra forma en `Vinilos`, agregalo en `Alias en Vinilos`. Podés cargar varios alias separados por `|`. El cotejo tolera diferencias de tildes, mayúsculas y puntuación. Si el título o alias identifica un solo álbum del artista, se cuenta aunque el año difiera. Cuando varios álbumes comparten el título, el año permite elegir uno.
- La búsqueda también reconoce variantes con o sin `The` al principio y etiquetas de edición como `(Remastered 2009)` o `(2018 Remix)`. En esas variantes, los años cargados deben coincidir. Las filas del mismo título y año que solo difieren en una etiqueta de edición reconocida cuentan como un álbum de referencia.
- Si el título de la copia queda sin cotejar y tiene un enlace a una edición en `DiscoGS`, la web usa el título y el año del máster de Discogs para buscarla en la discografía de estudio del artista. Así podés conservar el título de tapa en `Vinilos`. Si la edición carece de máster o el máster usa otro título, podés cargar un alias manual.
- Dos copias o reediciones del mismo título de referencia cuentan una sola vez. Si `Características` identifica el formato principal como single, EP, compilado o vivo, la copia queda fuera del conteo. El modal del artista muestra primero las tapas de tus copias. Debajo, la discografía completa aparece ordenada por año, con el total y el estado de cada álbum en la colección seleccionada. Cada título abre la ficha de una copia disponible o la referencia del álbum faltante. Estadísticas muestra todos los artistas de la colección seleccionada, con sus cantidades o el estado **Pendiente de referencia**. Cada nombre abre su ficha.

### Cajas con varios álbumes

Registrá la caja en una sola fila de `Vinilos` con el título de tapa y el enlace a la edición en `DiscoGS`. En `Álbumes por edición`, cargá una fila por cada álbum completo. Usá el ID numérico o el enlace de la edición y copiá el artista, el título y el año original desde `Discografía de estudio`. La edición 25193398 de Guns n' Roses, por ejemplo, tiene una fila para `Use Your Illusion I` y otra para `Use Your Illusion II`, ambas con año 1991.

Las relaciones confirmadas tienen prioridad sobre el cotejo por título, formato y máster. La tarjeta de la galería indica cuántos álbumes de estudio incluye la caja y su ficha muestra los títulos. La discografía cuenta cada uno una vez aunque también lo tengas por separado. En otra planilla, `setupStudioDiscography` crea la hoja de relaciones.

Para buscar candidatos, ejecutá `sugerirAlbumesPorEdicion` desde Apps Script. Revisa las cajas con enlace a Discogs que tengan `Box Set`, `Caja` o `Cofre` en `Características`. El registro de ejecución muestra las secciones del listado de pistas que coinciden con la discografía de referencia. Confirmá que la sección contenga el álbum completo antes de agregar su fila a `Álbumes por edición`.

### Importar desde MusicBrainz

1. Después de cargar el nombre en el catálogo `Artistas`, ejecutá `sugerirArtistasMusicBrainz` desde Apps Script. Completa `Sugerencias MusicBrainz` en `Registro MusicBrainz` para hasta 12 artistas por ejecución. En la fila de tipo `Artista`, verificá la identidad y pegá el enlace de su ficha o su identificador en `MBID artista`.
2. Ejecutá `importarDiscografiasMusicBrainz`. Lee hasta 12 artistas con MBID confirmado por ejecución y agrega filas de tipo `Álbum` al mismo registro. Los álbumes sin tipos secundarios vienen con `Sí`. Las bandas sonoras y colaboraciones quedan en `Revisar`. Vivos, compilados, remixes y demos se excluyen de la propuesta.
3. Filtrá el registro por artista. Revisá las filas de tipo `Álbum` cuyo `Lote` coincida con `Importación MusicBrainz` en la fila de tipo `Artista`. En `Incluir`, usá `Sí` o `No`. Cuando termines, escribí `Sí` en `Aprobar MusicBrainz` en la fila de tipo `Artista` y ejecutá `aplicarDiscografiasMusicBrainz`. El script agrega los títulos aprobados a `Discografía de estudio` con su fuente e identificador, conserva los títulos y alias existentes y evita duplicados.

`prepararRegistroMusicBrainz` sincroniza los nombres del catálogo con el registro sin consultar MusicBrainz. Al migrar una planilla anterior, reutiliza la hoja `MusicBrainz Propuestas` y copia los controles previos de `Artistas` a las nuevas filas de tipo `Artista`. En la planilla de la colección podés usar las vistas **Artistas pendientes** y **Álbumes** del mismo registro.

La galería lee `Discografía de estudio`. Las sugerencias e importaciones se ejecutan por separado y usan la [API de MusicBrainz](https://musicbrainz.org/doc/MusicBrainz_API) a un ritmo de hasta una consulta por segundo. Si querés volver a buscar un artista, borrá su celda `Sugerencias MusicBrainz`. Para actualizar una discografía, borrá `Importación MusicBrainz` y ejecutá la importación otra vez. La aprobación usa el lote que figure en esa celda.

Si MusicBrainz responde `503` o limita las consultas, el script reintenta con pausas crecientes y respeta `Retry-After` cuando el servidor lo envía. Si el servicio sigue ocupado, el log muestra el artista pendiente y cuántos segundos esperar. Al volver a ejecutar la función, retoma los artistas pendientes y conserva las propuestas de las tandas anteriores.

Si la importación termina con `artistasImportados: 0` y sin pausa, revisá `yaImportados`, `sinMbid`, `conSugerenciaPorConfirmar` y `mbidInvalidos` en el log.

## Discogs y portadas

Guardá el token en **Configuración del proyecto → Propiedades de la secuencia de comandos** con el nombre `DISCOGS_TOKEN`. El servidor lo usa para las consultas HTTP. Guardá en Git solo el código y la configuración sin credenciales.

- En `Vinilos`, pegá en `DiscoGS` el enlace a una edición concreta con `/release/ID`. La edición aporta la URL de portada, los créditos y los datos que usa la sincronización.
- Si tenés una portada propia, cargá su URL directa en `URL portada`. Esa URL tiene prioridad y evita consultar Discogs por la portada de esa copia. El cotejo de la discografía de estudio puede consultar la edición igualmente. El navegador descarga directamente la imagen desde la URL que recibió.
- La web filtra primero por colección y después resuelve portadas. Apps Script guarda los metadatos por ID de edición en caché durante un máximo de seis horas. Una URL ausente en caché aún puede requerir una consulta antes de mostrar la galería. Usar **Todos** amplía la cantidad de discos que se recorren.
- Si Discogs responde `429`, Apps Script pausa las consultas durante el intervalo de `Retry-After`, o 60 segundos si ese valor falta o es inválido. Las portadas disponibles en caché se pueden seguir mostrando.

### Funciones para ejecutar en el editor de Apps Script

| Función | Cuándo usarla |
| --- | --- |
| `setupDiscogsMetadataColumns` | Si faltan `País Edición` en `Vinilos` o `País Artista` en `Artistas`. Crea esas columnas. |
| `syncDiscogsMetadata` | Para rellenar `País Edición`, `Año Edición` o `Características` cuando falta un dato y hay un enlace a Discogs. Escribe en `Vinilos` y recalcula `Origen` cuando dispone de los países. Si la edición trae créditos, registra diferencias de *File Under*. |
| `findMissingDiscogsReleases` | Para proponer ediciones de discos sin enlace. Procesa 25 discos por defecto y guarda hasta tres candidatos por disco en `Discogs Pendientes`. Revisá la edición antes de copiar su URL a `Vinilos`. |
| `revisarFileUnderDiscogs` | Para comparar las claves de orden con los créditos que ya están en caché. El log muestra diferencias y cuántos discos quedaron sin contrastar. La clave en `Artistas` sigue definiendo el orden. |

`revisarFileUnderDiscogs` funciona en modo de solo lectura con los créditos disponibles en caché. Las entradas creadas antes de guardar créditos cuentan como pendientes de contrastar hasta que se renueven con una lectura de la edición.

## Verificación y diagnóstico

Para un chequeo local de sintaxis y formato antes de publicar:

```sh
node --check Code.js
node --check StudioDiscography.js
node --check MusicBrainz.js
node --check deploy.mjs
sed '1d;$d' JavaScript.html | node --check
git diff --check
```

En Apps Script, `testMultipleArtists` prueba nombres invertidos, comillas y colaboraciones con datos de ejemplo. `testCollectionFilter` lee la planilla y registra las colecciones detectadas. `testBootstrapSummary` ejecuta la carga completa para varias colecciones, incluida **Todos**. Puede consultar Discogs y generar recomendaciones del día.

Después de publicar, abrí `/exec` o el sitio, cambiá de colección y comprobá el desplegable y el orden de un artista. Si la galería demora, buscá **Rendimiento de carga** en **Ejecuciones** de Apps Script y en la consola del navegador. Los dos registros comparten un `id`.

| Campo del log | Cómo interpretarlo |
| --- | --- |
| `tiemposMs.leerVinilos` y `tiemposMs.leerArtistas` | Tiempo de lectura del catálogo y los nombres. |
| `tiemposMs.resolverPortadas` | Tiempo total en resolver las URLs de portada antes de responder. |
| `tiemposMs.leerDiscografias` | Tiempo de lectura e indexación de las discografías de estudio. |
| `discogs.httpMs` y `discogs.consultasHttp` | Tiempo de red y cantidad real de llamadas a Discogs. `aciertosCache`, `respuestas429` y `omitidasPorPausa` explican parte de la diferencia entre cargas. |
| `tiemposMs.obtenerRecomendaciones` | Tiempo de lectura o generación de las recomendaciones en Sheets. |
| `navegadorMs.esperarRespuesta` y `navegadorMs.actualizarInterfaz` | Tiempo hasta recibir los datos y tiempo de actualizar la interfaz. La descarga posterior de las imágenes se puede revisar desde la pestaña **Red** del navegador. |

Si el sitio muestra código anterior después de `clasp push`, verificá que la implementación de `/exec` se haya actualizado. Si el desplegable muestra orígenes, revisá los encabezados de `Vinilos` con `testHeaders` y la versión publicada. Si falla el registro de una recomendación, el punto de revisión es `markRecommendationListened` o `replaceRecommendation`. Esas funciones todavía usan índices del esquema anterior a la incorporación de `Coleccion` en `Recomendaciones Web`.
