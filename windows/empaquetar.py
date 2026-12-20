"""Arma el ZIP portátil a partir de Python embebido, dependencias x64 y el lanzador."""

import argparse
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile


WINDOWS = Path(__file__).resolve().parent
PROJECT = WINDOWS.parent
OUTPUT = PROJECT / "Buscar propiedades Windows.zip"
APP = "Buscar propiedades/"
FILES = APP + "archivos/"


def include(path):
    if path.parts[0] in {"bin", "include"} or "tests" in path.parts:
        return False
    if path.parts[0] != "PyQt6":
        return True
    # Qt incluye otros módulos grandes, como multimedia y 3D, que no usa la ventana.
    if path.parent == Path("PyQt6"):
        return path.name in {"__init__.py", "QtCore.pyd", "QtGui.pyd", "QtWidgets.pyd",
                             "QtSvg.pyd"} or path.match("sip.*.pyd")
    if path.parent == Path("PyQt6/Qt6/bin"):
        return path.stem in {"Qt6Core", "Qt6Gui", "Qt6Widgets", "Qt6Svg"} or path.name.startswith(
            ("concrt", "msvcp", "vcruntime"))
    return path.as_posix() in {
        "PyQt6/Qt6/plugins/platforms/qwindows.dll",
        "PyQt6/Qt6/plugins/platforms/qoffscreen.dll",
        "PyQt6/Qt6/plugins/imageformats/qsvg.dll",
        "PyQt6/Qt6/plugins/imageformats/qico.dll",
        "PyQt6/Qt6/plugins/iconengines/qsvgicon.dll",
    }


def package(build):
    deps = build / "deps"
    with ZipFile(OUTPUT, "w", ZIP_DEFLATED, compresslevel=5) as out:
        out.write(build / "buscar.exe", APP + "Buscar propiedades.exe")
        out.write(WINDOWS / "LEEME.txt", APP + "LEEME.txt")
        with ZipFile(build / "python.zip") as runtime:
            for name in runtime.namelist():
                out.writestr(FILES + name, runtime.read(name))
        for path in sorted(deps.rglob("*")):
            rel = path.relative_to(deps)
            if path.is_file() and include(rel):
                out.write(path, FILES + rel.as_posix())
        out.writestr(FILES + "qt.conf", "[Paths]\nPrefix=PyQt6/Qt6\nPlugins=plugins\n")
        for name in ("interfaz.py", "interfaz.qss", "searchdatahouse.py"):
            out.write(PROJECT / name, FILES + name)
        for path in (PROJECT / "iconos").iterdir():
            if path.suffix == ".svg" or path.name == "LICENSE":
                out.write(path, FILES + "iconos/" + path.name)
        for name in ("lanzador.c", "icono.rc", "casa.ico", "empaquetar.py"):
            out.write(WINDOWS / name, FILES + "windows/" + name)

    with ZipFile(OUTPUT) as archive:
        for required in ("python.exe", "pythonw.exe", "python313._pth", "python313.zip",
                         "playwright/driver/node.exe", "playwright/driver/package/cli.js",
                         "PyQt6/Qt6/plugins/platforms/qwindows.dll", "tzdata/zoneinfo/America/Santiago",
                         "interfaz.py", "searchdatahouse.py", "iconos/house.svg"):
            archive.getinfo(FILES + required)
        bad_file = archive.testzip()
        if bad_file:
            raise ValueError(f"Archivo dañado: {bad_file}")
    print(f"{OUTPUT} ({OUTPUT.stat().st_size / 1_000_000:.1f} MB)")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("build", type=Path, help="Carpeta con buscar.exe, python.zip y deps/")
    package(parser.parse_args().build)
