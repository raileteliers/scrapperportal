# Portal Inmobiliario con Playwright y Chrome

## Ventana de búsqueda

1. En Windows, extrae todo el ZIP y abre Buscar propiedades.exe.
   En Mac, abre Buscar propiedades.app en la carpeta scrapper.
2. Elige Casas o Departamentos y una comuna, o elige Con enlace y pulsa
   Pegar para usar una búsqueda que ya copiaste de Portal Inmobiliario.
3. Elige el máximo de avisos y pulsa Buscar y crear Excel.
4. Cuando termine, pulsa Abrir Excel. Para ver los archivos anteriores,
   pulsa Abrir carpeta de resultados.

Por comuna busca propiedades en venta sin límite de precio. Para otras
comunas o filtros, usa Con enlace. Puedes detener la búsqueda y repetirla
con las mismas opciones el mismo día para continuar desde el último avance.
En Resultados se guardan los Excel y en Resultados/.progreso los avances.
Si se repite una búsqueda ya completa, se crea otro Excel con esos datos.

## Windows x64

La versión portátil incluye Python y sus dependencias. Necesitas una
conexión a internet y Google Chrome o Microsoft Edge. Con ambos instalados
se usa Chrome. Las planillas se guardan en la carpeta Documentos del
usuario, dentro de Buscar propiedades > Resultados.

Mantén Buscar propiedades.exe junto a la carpeta archivos. Puedes crear
un acceso directo en el escritorio. Si solo tienes el código fuente y
Python 3.11 o superior, usa desde la carpeta del proyecto:

    py -m pip install -r requirements-gui.txt
    py interfaz.py

Para reconstruir el ZIP desde el código consulta windows/README.md.

## Instalación de la ventana en Mac

Requiere Python 3.11 o superior y Chrome. Instala las dependencias una vez:

    python3 -m pip install -r requirements-gui.txt

La aplicación para Mac con Apple Silicon debe quedar junto a interfaz.py.
Para tener un acceso en el escritorio, crea un alias en Finder. También
puedes abrir la ventana con:

    python3 interfaz.py

Para reconstruir el lanzador en Mac con las herramientas de Xcode:

    clang -fobjc-arc -framework Cocoa lanzador.m -o "Buscar propiedades.app/Contents/MacOS/BuscarPropiedades"
    codesign --force --sign - "Buscar propiedades.app"

## Uso desde terminal sin la ventana

Con Python 3.11 o superior y Google Chrome instalados, ejecuta:

    python3 -m pip install -r requirements.txt
    python3 searchdatahouse.py

Pega el enlace de resultados en la primera pregunta y presiona Enter. También
puedes elegir 2 y pegarlo en el segundo paso. Con 1 o Enter sin escribir nada
en la primera pregunta se buscan casas usadas en Las Condes. Si el enlace es
inválido, el menú vuelve a preguntar. Chrome se ejecuta en segundo plano.
Para ver la ventana, usa HEADLESS=false.

También puedes pasar la búsqueda directamente:

    LISTING_URL="https://www.portalinmobiliario.com/venta/departamento/providencia-metropolitana/" MAX_LISTINGS=5 python3 searchdatahouse.py

## Resultados y reanudación

MAX_LISTINGS indica el total de avisos deseado (300 por defecto). Si subes
el límite de 5 a 50 para el mismo enlace el mismo día, se conservan los 5
avisos y se buscan otros 45, incluso si la pausa fue a mitad de página.

- El Excel incluye el tipo, la ubicación, los filtros identificables y la
  fecha. Si ya existe, se agrega la hora. OUTPUT_XLSX permite elegir la ruta.
- El checkpoint JSON registra la página y la posición. Se guarda al terminar
  cada página, al llegar al límite y cada CHECKPOINT_EVERY_N avisos (50).
  Si cambia el orden, se revisa la página y se omiten avisos ya guardados.
  Los checkpoints antiguos sin posición se reinician desde la primera página.
- La reanudación usa el mismo enlace y tipo. Si ya se alcanzó el límite
  o se agotaron los resultados, se exportan los datos guardados. Para volver
  a buscar desde cero usa una ruta nueva en CHECKPOINT_FILE.
- SAVE_DEBUG_HTML=true guarda el HTML de la última página para diagnóstico.

## Precios en UF

Se usa la UF del día en America/Santiago. Se consulta MiIndicador con un
reintento y, si falla, la tabla del SII. El archivo .uf_cache.json guarda
solo la última cotización válida y se reutiliza únicamente para esa fecha.
Puedes cambiar su ubicación con UF_CACHE_FILE.

La hoja Session Info identifica la fuente, fecha y uso de la caché.
Si ambas fuentes fallan, se mantienen los precios publicados. Los avisos
en UF con superficie útil mantienen su cálculo de UF/m². Las conversiones
que requieren la cotización quedan como "Not listed" y se recalculan al
ejecutar otra vez con el mismo checkpoint cuando vuelva el servicio.
En Listings, la columna J (Price_UF_per_m2) divide el precio en UF por la
superficie útil en m². Solo esa celda se pinta de rojo cuando el resultado
sin redondear es menor que 60 UF/m². El valor exacto de 60 queda sin marcar.

## Pruebas locales sin Chrome ni red

    python3 -B -m unittest -v
