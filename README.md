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


## Alertas inteligentes
- Motor independiente en `src/alertas.py` con reglas de stock agotado, stock bajo y margen negativo.
- Persistencia local en SQLite: `data/alertas.db` (se crea automáticamente).
- Las alertas activas se conservan entre sesiones; pueden marcarse como atendidas.
- Cuando el inventario deja de cumplir una condición, la alerta pasa automáticamente a resuelta.
- La base SQLite es local y no se sube al repositorio.


## Movimientos de inventario
- Entradas y salidas registradas en SQLite en `data/movimientos.db`.
- Cada movimiento conserva producto, código, tipo, cantidad, motivo/referencia y fecha.
- El Excel original permanece intacto. El stock efectivo se calcula como stock base del Excel + entradas - salidas.
- El historial se separa por ruta del archivo Excel seleccionado para evitar mezclar movimientos de inventarios distintos.
- No se permiten salidas superiores al stock efectivo disponible.
- La base de datos es local y está excluida de Git.

### Herramientas del historial de movimientos
- Filtros por rango de fechas (formato AAAA-MM-DD), producto y tipo de movimiento.
- Exportación del resultado filtrado a Excel con hojas de resumen y detalle.
- Generación de un PDF horizontal con indicadores y tabla de movimientos.
- Copia de seguridad de SQLite mediante la API de respaldo de SQLite, sin copiar archivos WAL manualmente.
- Las exportaciones respetan los filtros activos; las tarjetas de resumen muestran el acumulado completo del inventario seleccionado.


## Centro de inteligencia de inventario
- Panel de alertas persistentes con detalle, historial y registro de atención.
- Configuración local de reglas para agotados, stock bajo y margen negativo.
- Parámetros configurables para el período de análisis y los días de cobertura deseados.
- Pronóstico orientativo de agotamiento a partir de las salidas registradas en SQLite.
- Sugerencia de reposición para alcanzar los días de cobertura configurados.
- Exportación del informe de inteligencia a Excel (hojas Alertas y Predicción) y PDF.
- Los pronósticos son estimaciones basadas en movimientos históricos; no representan una predicción garantizada de demanda.
- La configuración se guarda localmente en `data/inteligencia.db`, excluida del repositorio.


## Gestión de productos
- Alta de productos nuevos y validación de códigos duplicados.
- Edición de nombre, categoría, costo, precio de venta y stock mínimo.
- Búsqueda por código, nombre o categoría.
- Baja lógica y reactivación: los productos inactivos se conservan en el Excel como historial.
- Se conservan columnas adicionales del archivo, como proveedor o ubicación.
- El stock no se edita desde el catálogo; las entradas y salidas se registran en Movimientos.
- Las modificaciones se guardan mediante escritura temporal y reemplazo atómico del archivo Excel.

## Ventas y notas de entrega
- Punto de venta con selección de productos, cantidades y carrito.
- Modalidad de cobro seleccionable: Divisas (USD) o Bolívares (Bs.).
- Para operaciones en bolívares se solicita la tasa Bs. por USD; se guarda en cada nota y se utiliza para mostrar importes y totales históricos.
- Descuento individual por producto expresado en porcentaje, habilitado únicamente en modalidad Divisas (USD).
- En modalidad bolívares los descuentos quedan deshabilitados y el backend rechaza descuentos aunque se intente enviar una operación manipulada.
- El carrito y la nota muestran precio, descuento por línea e importe neto.
- Cada operación genera una nota de entrega PDF numerada con prefijo NDE.
- El documento incluye el detalle de mercancía, moneda, tasa de cambio cuando aplica, descuentos por producto, importes y espacios de firma de entrega y recepción.
- La nota aclara que es un documento de control interno y no sustituye una factura fiscal ni un comprobante de retención.
- Las salidas de inventario y el registro de la operación se guardan en una sola transacción SQLite.
- Historial con filtros por fecha, apertura/regeneración de notas PDF y anulación con reintegro de existencias.
- Los datos se separan por archivo de inventario. Las operaciones anteriores conservan sus registros históricos.

## QA automatizado
- Pruebas unitarias ejecutadas en GitHub Actions en cada push o pull request hacia main.
- Ejecutar localmente: `python -m unittest discover -s tests -v`.
