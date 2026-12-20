# Crear el ZIP de Windows x64

Desde la raíz del proyecto con Python 3, pip y Zig 0.14.1. Usa una carpeta
de compilación vacía fuera del proyecto. Ejemplo en macOS:

```sh
build="$(mktemp -d)"
curl -fLsS https://www.python.org/ftp/python/3.13.12/python-3.13.12-embed-amd64.zip -o "$build/python.zip"
python3 -m pip install --target "$build/deps" --platform win_amd64 --python-version 3.13 --implementation cp --abi cp313 --only-binary=:all: --no-compile -r requirements-gui.txt tzdata greenlet
cd windows
zig rc /fo "$build/icono.res" icono.rc
zig cc -target x86_64-windows-gnu -O2 -s -municode -Wl,--subsystem,windows lanzador.c "$build/icono.res" -o "$build/buscar.exe" -luser32
cd ..
python3 -B windows/empaquetar.py "$build"
```

El empaquetador escribe `Buscar propiedades Windows.zip` en la raíz del
proyecto y comprueba la integridad de sus archivos. Se especifica `tzdata`
explícitamente porque pip evalúa el marcador de plataforma en el equipo que
ejecuta la compilación. La versión embebida busca los módulos junto a
`python313.dll`, sin depender del Python del usuario.

Para la prueba final en Windows, extrae el ZIP, abre el ejecutable y haz
una búsqueda. Comprueba que el botón Abrir Excel abre la planilla correcta
en Documentos y que se puede detener otra búsqueda.
