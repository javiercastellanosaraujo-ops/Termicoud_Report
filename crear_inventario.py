
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from pathlib import Path
import random

carpeta = Path("data")
carpeta.mkdir(exist_ok=True)

archivo = carpeta / "inventario.xlsx"

categorias = {
    "Tecnología": ["Mouse", "Teclado", "Monitor", "Audífonos", "Cable USB"],
    "Oficina": ["Cuaderno", "Bolígrafo", "Carpeta", "Resma de papel"],
    "Accesorios": ["Mochila", "Cargador", "Soporte", "Adaptador"],
    "Hogar": ["Lámpara", "Organizador", "Termo", "Extensión"]
}

wb = Workbook()
ws = wb.active
ws.title = "Inventario"

encabezados = [
    "codigo", "nombre", "categoria",
    "precio_compra", "precio_venta",
    "stock", "min_stock"
]

ws.append(encabezados)

for columna in ws[1]:
    columna.font = Font(bold=True, color="FFFFFF")
    columna.fill = PatternFill("solid", fgColor="172554")
    columna.alignment = Alignment(horizontal="center")

for i in range(1, 251):
    categoria = random.choice(list(categorias))
    nombre = random.choice(categorias[categoria])

    compra = round(random.uniform(2, 80), 2)
    venta = round(compra * random.uniform(1.2, 1.8), 2)

    stock = random.randint(0, 100)
    minimo = random.randint(5, 20)

    ws.append([
        f"PROD-{i:04d}",
        f"{nombre} {i}",
        categoria,
        compra,
        venta,
        stock,
        minimo
    ])

anchos = [16, 28, 20, 18, 18, 12, 12]

for i, ancho in enumerate(anchos, start=1):
    ws.column_dimensions[get_column_letter(i)].width = ancho

ws.freeze_panes = "A2"
ws.auto_filter.ref = ws.dimensions

wb.save(archivo)

print(f"Inventario creado correctamente: {archivo}")
print("Total de productos: 250")
