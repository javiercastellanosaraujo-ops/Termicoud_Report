import sys
import tempfile
import unittest
from datetime import date, timedelta
from pathlib import Path
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "src"
if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))

import inteligencia


class InteligenciaTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.db = Path(self.temp.name) / "inteligencia_test.db"
        self.patch_db = patch.object(inteligencia, "DB_PATH", self.db)
        self.patch_db.start()

    def tearDown(self):
        self.patch_db.stop()
        self.temp.cleanup()

    def test_configuracion_persistente_y_validada(self):
        config = inteligencia.guardar_configuracion({
            "alerta_agotado": False, "alerta_stock_bajo": True,
            "alerta_margen_negativo": False, "dias_analisis": 14,
            "dias_cobertura": 45
        })
        self.assertEqual(config["dias_analisis"], 14)
        self.assertFalse(inteligencia.obtener_configuracion()["alerta_agotado"])
        with self.assertRaises(ValueError):
            inteligencia.guardar_configuracion({"dias_analisis": 0})

    def test_pronostico_calcula_consumo_y_reposicion(self):
        hoy = date(2026, 12, 10)
        movimientos = [
            {"tipo": "Salida", "codigo": "A", "cantidad": 30,
             "fecha": (hoy - timedelta(days=4)).strftime("%Y-%m-%d") + " 10:00:00"},
            {"tipo": "Entrada", "codigo": "A", "cantidad": 100,
             "fecha": hoy.strftime("%Y-%m-%d") + " 10:00:00"},
            {"tipo": "Salida", "codigo": "B", "cantidad": 20,
             "fecha": (hoy - timedelta(days=40)).strftime("%Y-%m-%d") + " 10:00:00"},
        ]
        resultado = inteligencia.calcular_predicciones(
            [{"codigo": "A", "nombre": "Producto A", "stock": 60},
             {"codigo": "B", "nombre": "Producto B", "stock": 10}],
            "inventario.xlsx", movimientos, fecha_hoy=hoy
        )
        a = next(x for x in resultado if x["codigo"] == "A")
        b = next(x for x in resultado if x["codigo"] == "B")
        self.assertEqual(a["salidas_periodo"], 30)
        self.assertEqual(a["dias_restantes"], 60.0)
        self.assertEqual(a["reposicion_sugerida"], 0)
        self.assertEqual(b["salidas_periodo"], 0)
        self.assertIsNone(b["dias_restantes"])

    def test_exporta_excel_y_pdf(self):
        alertas = [{"codigo": "A", "producto": "Producto A", "tipo": "stock_bajo",
                    "prioridad": "Alta", "estado": "Activa", "stock": 2,
                    "stock_minimo": 5, "creada_en": "2026-12-10", "observaciones": ""}]
        predicciones = [{"codigo": "A", "producto": "Producto A", "stock": 2,
                         "salidas_periodo": 10, "consumo_diario": 0.33,
                         "dias_restantes": 6.0, "reposicion_sugerida": 8,
                         "estado": "Agotamiento próximo"}]
        excel = Path(self.temp.name) / "reporte.xlsx"
        pdf = Path(self.temp.name) / "reporte.pdf"
        inteligencia.exportar_reporte_inteligencia(alertas, predicciones, excel)
        inteligencia.exportar_reporte_inteligencia_pdf(alertas, predicciones, pdf)
        self.assertTrue(excel.exists())
        self.assertGreater(excel.stat().st_size, 0)
        self.assertTrue(pdf.exists())
        self.assertGreater(pdf.stat().st_size, 0)


if __name__ == "__main__":
    unittest.main()
