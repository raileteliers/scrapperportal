import os
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

try:
    from PyQt6.QtWidgets import QApplication
except ModuleNotFoundError:
    QApplication = None
else:
    from PyQt6.QtTest import QTest
    import interfaz


@unittest.skipIf(QApplication is None, "Interfaz opcional: instala requirements-gui.txt")
class VentanaTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])
        cls.app.setStyle("Fusion")

    def setUp(self):
        self.results = Path(self.enterContext(TemporaryDirectory())).resolve() / "Resultados"
        self.window = interfaz.SearchWindow(self.results)
        self.window.show()
        self.addCleanup(self.window.close)

    def test_seleccion_y_cancelacion(self):
        w = self.window
        w.comuna.setCurrentText("Vitacura")
        w.kind.button(1).click()
        w.limit.setCurrentText("50")
        start = w.process.start
        with patch.object(w.process, "start", side_effect=lambda *_: start(
                sys.executable, ["-c", "import time; time.sleep(10)"])):
            w.search.click()
        self.assertTrue(w.process.waitForStarted(3000))
        env = w.process.processEnvironment()
        self.assertEqual(env.value("LISTING_URL"),
                         "https://www.portalinmobiliario.com/venta/departamento/vitacura-metropolitana")
        self.assertEqual(env.value("HEADLESS"), "true")
        self.assertEqual(env.value("MAX_LISTINGS"), "50")
        w.stop.click()
        w.process.waitForFinished(3000)
        self.assertEqual(w.heading.text(), "Búsqueda detenida")
        w.back.click()
        self.assertTrue(w.form.isVisible())
        self.assertEqual(w.comuna.currentText(), "Vitacura")
        self.assertEqual(w.kind.checkedId(), 1)

    def test_windows_documentos_y_proceso(self):
        w = self.window
        documents = self.results.parent / "María Pérez" / "Documentos"
        with patch.object(sys, "platform", "win32"), \
                patch.object(interfaz.QStandardPaths, "writableLocation", return_value=str(documents)), \
                patch.object(sys, "executable", str(documents / "pythonw.exe")), \
                patch.object(w.process, "start") as start:
            w.results = interfaz.results_directory()
            self.assertEqual(w.results, documents / "Buscar propiedades" / "Resultados")
            w.search.click()
        executable, args = start.call_args.args
        self.assertEqual(Path(executable), documents / "python.exe")
        self.assertIn("utf8", args)
        env = w.process.processEnvironment()
        self.assertEqual(Path(env.value("OUTPUT_XLSX")).parent, w.results)
        self.assertEqual(Path(env.value("UF_CACHE_FILE")).parent, w.results / ".progreso")
        self.assertTrue(Path(w.process.workingDirectory()).is_dir())

    def test_pantalla_con_escala_alta(self):
        w = self.window
        w.resize(600, 460)
        QTest.qWait(20)
        bar = w.scroll.verticalScrollBar()
        self.assertGreater(bar.maximum(), 0)
        bar.setValue(bar.maximum())
        self.assertTrue(w.search.visibleRegion().contains(w.search.rect().center()))

    def test_enlace_invalido_y_pegado(self):
        w = self.window
        w.mode.button(1).click()
        w.link.setText("https://otro.example/venta/casa")
        w.search.click()
        self.assertFalse(self.results.exists())
        self.assertIn("no es válido", w.warning.text())
        url = "https://www.portalinmobiliario.com/venta/casa/las-condes-metropolitana"
        self.app.clipboard().setText(f"[Las Condes]({url})")
        w.paste.click()
        self.assertFalse(w.warning.text())
        with patch.object(w.process, "start"):
            w.search.click()
        self.assertEqual(w.process.processEnvironment().value("LISTING_URL"), url)

    def test_exportar_y_abrir_archivo_correcto(self):
        import json
        from datetime import datetime
        import searchdatahouse as scraper
        import openpyxl

        w = self.window
        with patch.object(w.process, "start"):
            w.search.click()
        env = w.process.processEnvironment()
        state = scraper.empty_checkpoint_state()
        state.update(listing_url=env.value("LISTING_URL"), current_url="", property_type="casa",
                     rows=[{"Price_UF": 4500, "Useful_Area_m2": 80}])
        Path(env.value("CHECKPOINT_FILE")).write_text(json.dumps(state))
        day = datetime.now(scraper.CHILE_TZ).date().isoformat()
        cache = self.results / ".progreso" / "uf.json"
        cache.write_text(json.dumps({"date": day, "source": "SII", "value": 40000}))
        env.insert("UF_CACHE_FILE", str(cache))
        w.process.setProcessEnvironment(env)
        previous = Path(env.value("OUTPUT_XLSX"))
        previous.touch()
        w.process.start(sys.executable, ["-B", str(interfaz.BASE / "searchdatahouse.py")])
        self.assertTrue(w.process.waitForFinished(15000))
        QTest.qWait(10)
        self.assertTrue(w.open_excel.isVisible(), w.detail.text())
        self.assertNotEqual(w.output, previous)
        self.assertEqual(w.output.parent, self.results)
        workbook = openpyxl.load_workbook(w.output)
        self.assertEqual(workbook["Listings"]["J2"].value, 56.25)
        self.assertTrue(workbook["Listings"]["J2"].fill.fgColor.rgb.endswith("FFC7CE"))
        workbook.close()
        with patch.object(interfaz.QDesktopServices, "openUrl", return_value=True) as launch:
            w.open_excel.click()
            self.assertEqual(Path(launch.call_args.args[0].toLocalFile()), w.output)
