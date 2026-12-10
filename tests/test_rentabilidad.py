import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "src"
if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))

import rentabilidad


class RentabilidadTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.productos = [
            {"codigo": "A", "nombre": "Producto A", "categoria": "Hogar",
             "precio_compra": 60, "precio_venta": 100, "stock": 10},
            {"codigo": "B", "nombre": "Producto B", "categoria": "Hogar",
             "precio_compra": 90, "precio_venta": 80, "stock": 5},
            {"codigo": "C", "nombre": "Producto C", "categoria": "Oficina",
             "precio_compra": 50, "precio_venta": 100, "stock": 0},
        ]

    def tearDown(self):
        self.temp.cleanup()

    def test_calcula_margen_markup_y_valoracion(self):
        a = rentabilidad.analizar_rentabilidad(self.productos)
        self.assertEqual(a["total_productos"], 3)
        self.assertEqual(a["unidades"], 15)
        self.assertAlmostEqual(a["valor_compra"], 1050)
        self.assertAlmostEqual(a["valor_venta"], 1400)
        self.assertAlmostEqual(a["ganancia_potencial"], 350)
        self.assertAlmostEqual(a["margen_global"], 25)
        self.assertAlmostEqual(a["markup_global"], 33.333333, places=4)

    def test_detecta_perdida_y_precio_objetivo(self):
        a = rentabilidad.analizar_rentabilidad(self.productos, margen_objetivo=25)
        b = next(p for p in a["productos"] if p["codigo"] == "B")
        self.assertEqual(b["estado"], "Pérdida")
        self.assertAlmostEqual(b["precio_sugerido"], 120)
        self.assertAlmostEqual(b["ajuste_precio"], 40)
        self.assertEqual(len(a["productos_en_perdida"]), 1)

    def test_filtra_por_busqueda_y_categoria(self):
        a = rentabilidad.analizar_rentabilidad(self.productos, busqueda="producto b")
        self.assertEqual([p["codigo"] for p in a["productos"]], ["B"])
        b = rentabilidad.analizar_rentabilidad(self.productos, categoria="Oficina")
        self.assertEqual([p["codigo"] for p in b["productos"]], ["C"])

    def test_valida_margen_objetivo(self):
        for valor in (-1, 100, "abc"):
            with self.subTest(valor=valor), self.assertRaises(ValueError):
                rentabilidad.analizar_rentabilidad(self.productos, margen_objetivo=valor)

    def test_modulo_interfaz_compila_sin_ejecutar_tkinter(self):
        app = SRC / "app.py"
        compile(app.read_text(encoding="utf-8"), str(app), "exec")

    def test_exporta_excel_y_pdf(self):
        analisis = rentabilidad.analizar_rentabilidad(self.productos)
        excel = Path(self.temp.name) / "rentabilidad.xlsx"
        pdf = Path(self.temp.name) / "rentabilidad.pdf"
        rentabilidad.exportar_excel(analisis, excel)
        rentabilidad.exportar_pdf(analisis, pdf)
        self.assertTrue(excel.exists())
        self.assertGreater(excel.stat().st_size, 0)
        self.assertTrue(pdf.exists())
        self.assertGreater(pdf.stat().st_size, 0)


if __name__ == "__main__":
    unittest.main()
