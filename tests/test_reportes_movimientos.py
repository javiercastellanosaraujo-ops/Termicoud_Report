import sqlite3
import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "src"
if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))

import movimientos
from reportes_movimientos import (
    validar_fechas, exportar_movimientos_excel,
    exportar_movimientos_pdf, crear_respaldo_movimientos
)


class ReportesMovimientosTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.folder = Path(self.temp.name)
        self.db = self.folder / "movimientos.db"
        self.patch_db = patch.object(movimientos, "DB_PATH", self.db)
        self.patch_db.start()
        self.origen = str(self.folder / "inventario.xlsx")

    def tearDown(self):
        self.patch_db.stop()
        self.temp.cleanup()

    def test_filtros_por_codigo_tipo_y_fecha(self):
        movimientos.registrar_movimiento(
            self.origen, "SKU-1", "Mouse", "Entrada", 5, "Compra", 10
        )
        hoy = date.today().isoformat()
        por_codigo = movimientos.listar_movimientos(self.origen, codigo="SKU-1")
        por_tipo = movimientos.listar_movimientos(self.origen, filtro="Entrada")
        por_fecha = movimientos.listar_movimientos(
            self.origen, fecha_desde=hoy, fecha_hasta=hoy
        )
        self.assertEqual(len(por_codigo), 1)
        self.assertEqual(len(por_tipo), 1)
        self.assertEqual(len(por_fecha), 1)

    def test_validacion_de_rango_de_fechas(self):
        validar_fechas("2026-12-01", "2026-12-31")
        with self.assertRaises(ValueError):
            validar_fechas("2026-12-31", "2026-12-01")
        with self.assertRaises(ValueError):
            validar_fechas("01/12/2026", None)

    def test_exportar_excel_pdf_y_respaldo(self):
        movimientos.registrar_movimiento(
            self.origen, "SKU-1", "Mouse", "Entrada", 5, "Compra", 10
        )
        registros = movimientos.listar_movimientos(self.origen)
        excel = self.folder / "reporte.xlsx"
        pdf = self.folder / "reporte.pdf"
        respaldo = self.folder / "respaldo.db"
        exportar_movimientos_excel(registros, excel)
        exportar_movimientos_pdf(registros, pdf)
        crear_respaldo_movimientos(respaldo, self.db)
        self.assertGreater(excel.stat().st_size, 0)
        self.assertGreater(pdf.stat().st_size, 0)
        self.assertGreater(respaldo.stat().st_size, 0)

        conn = sqlite3.connect(respaldo)
        try:
            total = conn.execute(
                "SELECT COUNT(*) FROM movimientos"
            ).fetchone()[0]
        finally:
            conn.close()
        self.assertEqual(total, 1)


if __name__ == "__main__":
    unittest.main()
