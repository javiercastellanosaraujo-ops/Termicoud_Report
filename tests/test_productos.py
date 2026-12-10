import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "src"
if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))

import productos


class ProductosTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.archivo = Path(self.temp.name) / "inventario.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "Inventario"
        ws.append(["SKU", "Producto", "Categoría", "Costo (USD)", "Precio venta (USD)", "Stock", "Stock mínimo", "Proveedor"])
        ws.append(["A-1", "Producto A", "General", 5, 9, 20, 3, "Proveedor X"])
        wb.save(self.archivo)
        wb.close()

    def tearDown(self):
        self.temp.cleanup()

    def datos(self, **cambios):
        datos = {"codigo": "B-2", "nombre": "Producto B", "categoria": "Hogar",
                 "precio_compra": 4.5, "precio_venta": 8, "min_stock": 2}
        datos.update(cambios)
        return datos

    def test_agrega_producto_sin_perder_columnas_adicionales(self):
        productos.agregar_producto(self.archivo, self.datos())
        wb = load_workbook(self.archivo, data_only=True)
        ws = wb["Inventario"]
        self.assertEqual(ws.cell(2, 8).value, "Proveedor X")
        self.assertEqual(ws.cell(3, 1).value, "B-2")
        self.assertEqual(ws.cell(3, 6).value, None)
        wb.close()

    def test_rechaza_codigo_duplicado_sin_alterar_archivo(self):
        with self.assertRaises(ValueError):
            productos.agregar_producto(self.archivo, self.datos(codigo="a-1"))
        self.assertEqual(len(productos.listar_productos(self.archivo)), 1)

    def test_actualiza_datos_comerciales_sin_tocar_stock_ni_proveedor(self):
        productos.actualizar_producto(self.archivo, "A-1", self.datos(codigo="A-1", nombre="Nombre nuevo"))
        wb = load_workbook(self.archivo, data_only=True)
        ws = wb["Inventario"]
        self.assertEqual(ws.cell(2, 2).value, "Nombre nuevo")
        self.assertEqual(ws.cell(2, 6).value, 20)
        self.assertEqual(ws.cell(2, 8).value, "Proveedor X")
        wb.close()

    def test_desactivar_es_reversible_y_no_elimina_fila(self):
        productos.cambiar_estado_producto(self.archivo, "A-1", False)
        self.assertEqual(productos.listar_productos(self.archivo), [])
        self.assertEqual(productos.listar_productos(self.archivo, incluir_inactivos=True)[0]["estado"], "Inactivo")
        productos.cambiar_estado_producto(self.archivo, "A-1", True)
        self.assertEqual(len(productos.listar_productos(self.archivo)), 1)

    def test_valida_campos_y_stock_minimo_entero(self):
        with self.assertRaises(ValueError):
            productos.agregar_producto(self.archivo, self.datos(nombre=""))
        with self.assertRaises(ValueError):
            productos.agregar_producto(self.archivo, self.datos(min_stock=1.5))

    def test_carga_inventario_excluye_productos_inactivos(self):
        from main import cargar_excel
        productos.cambiar_estado_producto(self.archivo, "A-1", False)
        productos.agregar_producto(self.archivo, self.datos())
        activos = cargar_excel(self.archivo)
        self.assertEqual(len(activos), 1)
        self.assertEqual(activos[0]["codigo"], "B-2")

    def test_estado_stock_con_formula_no_se_confunde_con_estado_catalogo(self):
        from main import cargar_excel
        wb = load_workbook(self.archivo)
        ws = wb["Inventario"]
        ws.cell(1, 9).value = "Estado"
        ws.cell(2, 9).value = '=IF(F2=0,"Agotado",IF(F2<=G2,"Stock bajo","Disponible"))'
        wb.save(self.archivo)
        wb.close()

        producto = productos.listar_productos(self.archivo, incluir_inactivos=True)[0]
        self.assertEqual(producto["estado"], "Activo")
        self.assertEqual(len(cargar_excel(self.archivo)), 1)

        productos.cambiar_estado_producto(self.archivo, "A-1", False)
        wb = load_workbook(self.archivo, data_only=False)
        ws = wb["Inventario"]
        self.assertEqual(ws.cell(2, 9).value, '=IF(F2=0,"Agotado",IF(F2<=G2,"Stock bajo","Disponible"))')
        self.assertEqual(ws.cell(1, 10).value, "Estado catálogo")
        self.assertEqual(ws.cell(2, 10).value, "Inactivo")
        wb.close()
        with self.assertRaisesRegex(ValueError, "no contiene productos"):
            cargar_excel(self.archivo)

    def test_reconoce_alias_status_en_excel(self):
        from main import cargar_excel
        wb = load_workbook(self.archivo)
        ws = wb["Inventario"]
        ws.cell(1, 9).value = "Status"
        ws.cell(2, 9).value = "Inactivo"
        wb.save(self.archivo)
        wb.close()
        with self.assertRaisesRegex(ValueError, "no contiene productos"):
            cargar_excel(self.archivo)


if __name__ == "__main__":
    unittest.main()
