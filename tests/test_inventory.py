"""Pruebas de inventario y reportes que no dependen del hardware."""

import json
import os
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import InfoSystem_backend as backend
import InfoSystem_GUI as gui
import report_generator as reporter


class InventoryHelpersTest(unittest.TestCase):
    def test_cpu_generation(self):
        cases = {
            "Intel(R) Core(TM) i5-12400": "12ª Generación",
            "Intel(R) Core(TM) i7-8700K": "8ª Generación",
            "12th Gen Intel(R) Core(TM) i5-1235U": "12ª Generación",
            "Intel(R) Core(TM) i5-1340P": "13ª Generación",
            "Intel(R) Core(TM) Ultra 7 155H": "Intel Core Ultra Serie 1",
            "Intel(R) Core(TM) Ultra 9 285K": "Intel Core Ultra Serie 2",
            "AMD Ryzen 5 5600X": "Serie Ryzen 5000",
            "AMD Ryzen 7 7800X3D": "Serie Ryzen 7000",
            "AMD Ryzen AI 9 365": "Serie Ryzen 3000",
            "Intel(R) Xeon(R) Silver 4210": "Intel Xeon",
        }
        for name, expected in cases.items():
            self.assertEqual(backend.detect_cpu_generation(name), expected, name)

    def test_ipv4_and_adapter_kind(self):
        self.assertTrue(backend.is_ipv4("192.168.1.10"))
        self.assertFalse(backend.is_ipv4("fe80::1"))
        self.assertFalse(backend.is_ipv4("10.0.0.256"))
        self.assertEqual(backend.classify_adapter("Intel(R) Ethernet Connection I219-V"), "Ethernet")
        self.assertEqual(backend.classify_adapter("Realtek PCIe GbE Family Controller"), "Ethernet")
        self.assertEqual(backend.classify_adapter("Intel(R) Wi-Fi 6 AX201"), "Wi-Fi")
        self.assertEqual(backend.classify_adapter("Hyper-V Virtual Ethernet Adapter"), "Virtual")
        self.assertEqual(backend.classify_adapter("Bluetooth Device (Personal Area Network)"), "Bluetooth")

    def test_serial_and_capacity(self):
        self.assertEqual(backend._clean_serial("A B C D E F 1 2"), "ABCDEF12")
        self.assertEqual(backend._clean_serial("To be filled by O.E.M."), "No disponible")
        self.assertEqual(backend._clean_serial(None), "No disponible")
        self.assertEqual(backend._format_gb(16 * 1024 ** 3), "16 GB")
        self.assertEqual(backend._format_gb(None), "No disponible")

    def test_pending_reboot_summary(self):
        clear = {key: False for key, _label in backend.REBOOT_REASONS}
        summary = backend.describe_pending_reboot(clear)
        self.assertEqual(summary["Reinicio pendiente"], "No")
        self.assertEqual(summary["Motivos"], "Ninguno")
        flagged = dict(clear)
        flagged["windows_update"] = True
        summary = backend.describe_pending_reboot(flagged)
        self.assertEqual(summary["Reinicio pendiente"], "Sí")
        self.assertEqual(summary["Windows Update"], "Sí")
        self.assertIn("Windows Update", summary["Motivos"])
        unknown = dict(clear)
        unknown["cbs"] = None
        summary = backend.describe_pending_reboot(unknown)
        self.assertEqual(summary["Reinicio pendiente"], "No confirmado")
        self.assertEqual(summary["Servicios de componentes"], "No se pudo consultar")

    def test_sections_and_filename(self):
        self.assertEqual(gui.resolve_sections("all")[:2], ["system", "network"])
        self.assertEqual(gui.resolve_sections("os, cpu"), ["cpu", "os"])
        with self.assertRaises(ValueError):
            gui.resolve_sections("gpu")
        self.assertIn("DOMINIO", reporter.safe_filename_part("PC.DOMINIO.local"))
        self.assertNotIn(":", reporter.safe_filename_part("PC:uno"))


class ReportGenerationTest(unittest.TestCase):
    def sample(self):
        return {
            "bios": {"Versión BIOS": "1.2", "Número de serie": "ABC123"},
            "os": {"Sistema operativo": "Windows <11> & Compañía"},
            "disks": [],
            "printers": [{"Error": "No se pudo leer"}],
            "software": [{
                "Nombre": "Café & Té <b>",
                "Versión": "1.0",
                "Vendedor": "A",
                "Fecha de instalación": "2024-03-15",
                "Tamaño": "12 MB",
            }],
        }

    def test_reports_escape_and_keep_hostname(self):
        meta = {
            "aplicacion": "System Info Reporter",
            "version": "2.0.0",
            "generado": "2026-11-28 18:00:00",
            "hostname": "PC.DOMINIO.local",
            "empresa": "",
            "tecnico": "Mesa",
            "codigo_activo": "",
        }
        with tempfile.TemporaryDirectory() as folder:
            files, problems = reporter.write_reports(
                self.sample(),
                folder,
                ["html", "pdf", "excel", "json", "xlsx"],
                meta,
            )
            self.assertEqual(problems, [])
            self.assertEqual(len(files), 4)
            names = [Path(path).name for path in files]
            self.assertTrue(all("PC.DOMINIO.local" in name for name in names))
            html = Path(files[0]).read_text(encoding="utf-8")
            self.assertIn("Windows &lt;11&gt; &amp; Compañía", html)
            self.assertIn("Café &amp; Té &lt;b&gt;", html)
            self.assertIn("Versión BIOS", html)
            self.assertIn("Sin registros.", html)
            self.assertNotIn("<script>", html)
            payload = json.loads(Path(next(path for path in files if path.endswith(".json"))).read_text(encoding="utf-8"))
            self.assertEqual(payload["inventario"]["software"][0]["Nombre"], "Café & Té <b>")
            self.assertEqual(payload["meta"]["tecnico"], "Mesa")
            labels = {row[0] for row in reporter.meta_rows(meta)}
            self.assertNotIn("Empresa", labels)
            self.assertIn("Técnico", labels)


class WindowTest(unittest.TestCase):
    def test_window_builds(self):
        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        from PyQt5.QtCore import QSettings
        from PyQt5.QtWidgets import QApplication

        app = QApplication.instance() or QApplication([])
        settings = QSettings("SystemInfoReporter", "Inventario")
        settings.clear()
        settings.sync()
        window = gui.MainWindow()
        try:
            self.assertEqual(window.windowTitle(), f"{backend.APP_NAME} {backend.APP_VERSION}")
            self.assertTrue(window.section_boxes["Programas instalados"].isChecked())
            self.assertIn("bitlocker", window._selected_keys())
            self.assertIn("pending_reboot", window._selected_keys())
            window.section_boxes["Discos"].setChecked(False)
            self.assertNotIn("disks", window._selected_keys())
            window.close()
            app.processEvents()
        finally:
            settings.clear()
            settings.sync()


if __name__ == "__main__":
    unittest.main()
