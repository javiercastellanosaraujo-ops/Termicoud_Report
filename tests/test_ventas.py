import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "src"
if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))

import movimientos
import ventas


class VentasTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.db = Path(self.temp.name) / "ventas_test.db"
        self.patch_mov = patch.object(movimientos, "DB_PATH", self.db)
        self.patch_ventas = patch.object(ventas, "DB_PATH", self.db)
        self.patch_mov.start()
        self.patch_ventas.start()
        self.origen = str(Path(self.temp.name) / "inventario.xlsx")
        self.productos = [
            {"codigo": "SKU-1", "nombre": "Mouse", "stock": 10,
             "stock_excel": 10, "precio_venta": 12.50},
            {"codigo": "SKU-2", "nombre": "Teclado", "stock": 4,
             "stock_excel": 4, "precio_venta": 25.00},
        ]

    def tearDown(self):
        self.patch_ventas.stop()
        self.patch_mov.stop()
        self.temp.cleanup()

    def test_venta_descuenta_stock_y_guarda_detalle(self):
        venta = ventas.crear_venta(
            self.origen, self.productos,
            [{"codigo": "SKU-1", "cantidad": 2}],
            cliente="Cliente prueba", metodo_pago="Transferencia"
        )
        self.assertEqual(venta["subtotal"], 25.0)
        self.assertEqual(venta["total"], 25.0)
        self.assertEqual(venta["estado"], "Emitida")
        self.assertEqual(len(venta["items"]), 1)
        actual = movimientos.aplicar_movimientos(self.productos, self.origen)
        self.assertEqual(actual[0]["stock"], 8)
        self.assertTrue(venta["numero"].startswith("NDE-"))

    def test_stock_insuficiente_no_crea_venta_ni_movimiento(self):
        with self.assertRaisesRegex(ValueError, "Stock insuficiente"):
            ventas.crear_venta(
                self.origen, self.productos,
                [{"codigo": "SKU-2", "cantidad": 5}]
            )
        self.assertEqual(ventas.listar_ventas(self.origen), [])
        self.assertEqual(movimientos.listar_movimientos(self.origen), [])

    def test_descuento_valida_y_calcula_total(self):
        venta = ventas.crear_venta(
            self.origen, self.productos,
            [{"codigo": "SKU-1", "cantidad": 2},
             {"codigo": "SKU-2", "cantidad": 1}],
            descuento=5
        )
        self.assertEqual(venta["subtotal"], 50.0)
        self.assertEqual(venta["descuento"], 5.0)
        self.assertEqual(venta["total"], 45.0)

    def test_anulacion_reintegra_stock_solo_una_vez(self):
        venta = ventas.crear_venta(
            self.origen, self.productos, [{"codigo": "SKU-1", "cantidad": 3}]
        )
        self.assertEqual(movimientos.aplicar_movimientos(self.productos, self.origen)[0]["stock"], 7)
        anulada = ventas.anular_venta(venta["id"])
        self.assertEqual(anulada["estado"], "Anulada")
        self.assertEqual(movimientos.aplicar_movimientos(self.productos, self.origen)[0]["stock"], 10)
        with self.assertRaisesRegex(ValueError, "ya está anulada"):
            ventas.anular_venta(venta["id"])
        self.assertEqual(movimientos.aplicar_movimientos(self.productos, self.origen)[0]["stock"], 10)

    def test_ventas_se_aislan_por_archivo(self):
        ventas.crear_venta(
            self.origen, self.productos, [{"codigo": "SKU-1", "cantidad": 1}]
        )
        otro = str(Path(self.temp.name) / "otro.xlsx")
        self.assertEqual(ventas.listar_ventas(otro), [])
        self.assertEqual(movimientos.aplicar_movimientos(self.productos, otro)[0]["stock"], 10)

    def test_rechaza_cantidad_invalida_y_descuento_excesivo(self):
        with self.assertRaises(ValueError):
            ventas.crear_venta(self.origen, self.productos,
                               [{"codigo": "SKU-1", "cantidad": 0}])
        with self.assertRaisesRegex(ValueError, "descuento no puede superar"):
            ventas.crear_venta(self.origen, self.productos,
                               [{"codigo": "SKU-1", "cantidad": 1}], descuento=99)
        self.assertEqual(ventas.listar_ventas(self.origen), [])

    def test_genera_nota_entrega_pdf(self):
        venta = ventas.crear_venta(
            self.origen, self.productos, [{"codigo": "SKU-1", "cantidad": 1}]
        )
        destino = Path(self.temp.name) / "nota_entrega.pdf"
        ventas.generar_nota_entrega_pdf(venta, destino)
        self.assertTrue(destino.exists())
        self.assertGreater(destino.stat().st_size, 500)


if __name__ == "__main__":
    unittest.main()
