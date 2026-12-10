import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

# Permite importar los módulos de la aplicación ubicados en src/.
ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "src"
if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))

import movimientos


class MovimientosTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.db = Path(self.temp.name) / "movimientos_test.db"
        self.patch_db = patch.object(movimientos, "DB_PATH", self.db)
        self.patch_db.start()
        self.origen = str(Path(self.temp.name) / "inventario.xlsx")
        self.productos = [{"codigo": "SKU-1", "nombre": "Producto prueba", "stock": 10}]

    def tearDown(self):
        self.patch_db.stop()
        self.temp.cleanup()

    def test_entrada_y_salida_actualizan_stock_efectivo(self):
        movimientos.registrar_movimiento(self.origen, "SKU-1", "Producto prueba", "Entrada", 5, "Compra", 10)
        movimientos.registrar_movimiento(self.origen, "SKU-1", "Producto prueba", "Salida", 3, "Consumo", 15)
        resultado = movimientos.aplicar_movimientos(self.productos, self.origen)
        self.assertEqual(resultado[0]["stock"], 12)

    def test_no_permite_salida_superior_al_stock(self):
        with self.assertRaises(ValueError):
            movimientos.registrar_movimiento(self.origen, "SKU-1", "Producto prueba", "Salida", 11, "Salida", 10)

    def test_movimientos_se_aislan_por_archivo(self):
        movimientos.registrar_movimiento(self.origen, "SKU-1", "Producto prueba", "Entrada", 4, "Compra", 10)
        otro_origen = str(Path(self.temp.name) / "otro.xlsx")
        resultado = movimientos.aplicar_movimientos(self.productos, otro_origen)
        self.assertEqual(resultado[0]["stock"], 10)

    def test_rechaza_cantidad_no_positiva(self):
        with self.assertRaises(ValueError):
            movimientos.registrar_movimiento(self.origen, "SKU-1", "Producto prueba", "Entrada", 0, "Compra", 10)


if __name__ == "__main__":
    unittest.main()
