# Termicoud AutoReport

Aplicación de escritorio en Python para cargar inventarios desde Excel, visualizar indicadores y generar reportes PDF.

## Requisitos
- Windows 10/11
- Python 3.11 o superior

## Instalación
```bash
py -m venv venv
venv\\Scripts\\activate
pip install -r requirements.txt
```

## Ejecución
Desde la carpeta raíz del proyecto:
```bash
python src/app.py
```

El archivo inicial es `data/inventario.xlsx`. Los reportes se guardan en `reports/`.

## Formato del Excel
AutoReport reconoce encabezados equivalentes en español. Por ejemplo: `SKU` o `codigo`, `Producto` o `nombre`, `Categoría`, `Costo (USD)` o `precio_compra`, `Precio venta (USD)` o `precio_venta`, `Stock` y `Stock mínimo` o `min_stock`. La aplicación busca la hoja que contenga esas columnas y no exige que el Excel tenga únicamente siete columnas; puede incluir marca, proveedor, ubicación y otros datos adicionales.

## Diseño
- Interfaz de escritorio renovada con navegación lateral oscura, acentos azul eléctrico y fondos claros.
- Panel principal con tarjetas de indicadores, panel de archivo activo y tabla de rentabilidad.
- Inventario con tabla estilizada, filtros y estados diferenciados.
- Historial de reportes con tabla y acciones consistentes.
- Reportes PDF con portada ejecutiva, indicadores, rentabilidad, alertas de stock y detalle completo del inventario.

## Nota
Esta versión conserva la lógica y los módulos funcionales previamente probados. La nueva presentación visual debe validarse en Windows, especialmente el tamaño de ventana y la legibilidad de las tablas.
