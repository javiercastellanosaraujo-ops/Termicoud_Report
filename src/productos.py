"""Gestión segura de productos sobre el Excel de inventario.

Conserva columnas adicionales y fórmulas ajenas al módulo. El stock no se edita
desde aquí: las variaciones deben registrarse en Movimientos.
"""
import os
import tempfile
from pathlib import Path

from openpyxl import load_workbook

from main import normalizar_encabezado

CAMPOS = ("codigo", "nombre", "categoria", "precio_compra", "precio_venta", "min_stock")
ETIQUETAS = {
    "codigo": ("codigo", "sku", "id producto"),
    "nombre": ("nombre", "producto", "descripcion"),
    "categoria": ("categoria", "familia"),
    "precio_compra": ("precio compra", "costo", "costo usd", "costo (usd)", "precio de compra"),
    "precio_venta": ("precio venta", "precio venta usd", "precio venta (usd)", "precio de venta", "pvp"),
    "min_stock": ("stock minimo", "minimo", "stock min", "min stock"),
    "estado_catalogo": ("estado catalogo", "estado producto", "estatus catalogo", "status catalogo"),
}


def _normalizar(valor):
    return normalizar_encabezado(valor)


def _mapear_columnas(hoja):
    encabezados = [_normalizar(c.value) for c in hoja[1]]
    columnas = {}
    for campo, alias in ETIQUETAS.items():
        for indice, encabezado in enumerate(encabezados, start=1):
            if encabezado == campo or encabezado in {_normalizar(a) for a in alias}:
                columnas[campo] = indice
                break
    faltan = [campo for campo in CAMPOS if campo not in columnas]
    if faltan:
        raise ValueError("Faltan columnas obligatorias en el Excel: " + ", ".join(faltan))
    # Compatibilidad con inventarios antiguos: solo reutiliza "Estado" si
    # contiene estados del catálogo, nunca si contiene fórmulas/estados de stock.
    if "estado_catalogo" not in columnas:
        indice_estado = next((i for i, h in enumerate(encabezados, start=1)
                              if h in ("estado", "estatus", "status")), None)
        if indice_estado:
            valores = [str(hoja.cell(f, indice_estado).value or "").strip().casefold()
                       for f in range(2, hoja.max_row + 1)
                       if hoja.cell(f, columnas["codigo"]).value not in (None, "")]
            if all(v in ("", "activo", "inactivo") for v in valores):
                columnas["estado_catalogo"] = indice_estado
    return columnas


def _abrir(ruta):
    ruta = Path(ruta)
    if not ruta.is_file():
        raise FileNotFoundError(f"No se encontró el inventario: {ruta}")
    libro = load_workbook(ruta)
    for hoja in libro.worksheets:
        try:
            columnas = _mapear_columnas(hoja)
            return libro, hoja, columnas
        except ValueError:
            continue
    libro.close()
    raise ValueError("No se encontró una hoja con las columnas requeridas del inventario.")


def _guardar_atomico(libro, ruta):
    ruta = Path(ruta)
    temporal = None
    try:
        fd, temporal = tempfile.mkstemp(prefix=f".{ruta.stem}_", suffix=ruta.suffix, dir=str(ruta.parent))
        os.close(fd)
        libro.save(temporal)
        os.replace(temporal, ruta)
    finally:
        if temporal and os.path.exists(temporal):
            os.remove(temporal)
        libro.close()


def _texto(valor, campo):
    resultado = str(valor or "").strip()
    if not resultado:
        raise ValueError(f"El campo {campo} es obligatorio.")
    return resultado


def _numero(valor, campo, permitir_cero=True):
    try:
        numero = float(str(valor).strip().replace(",", "."))
    except (TypeError, ValueError):
        raise ValueError(f"{campo} debe ser numérico.")
    if numero < 0 or (not permitir_cero and numero <= 0):
        raise ValueError(f"{campo} no puede ser negativo.")
    return numero


def _validar(datos):
    limpio = {
        "codigo": _texto(datos.get("codigo"), "Código"),
        "nombre": _texto(datos.get("nombre"), "Nombre"),
        "categoria": _texto(datos.get("categoria") or "Sin categoría", "Categoría"),
        "precio_compra": _numero(datos.get("precio_compra"), "Precio de compra"),
        "precio_venta": _numero(datos.get("precio_venta"), "Precio de venta"),
        "min_stock": _numero(datos.get("min_stock", 0), "Stock mínimo"),
    }
    if not limpio["min_stock"].is_integer():
        raise ValueError("El stock mínimo debe ser un número entero.")
    limpio["min_stock"] = int(limpio["min_stock"])
    return limpio


def listar_productos(ruta, incluir_inactivos=False):
    libro, hoja, columnas = _abrir(ruta)
    try:
        resultado = []
        for fila in range(2, hoja.max_row + 1):
            codigo = hoja.cell(fila, columnas["codigo"]).value
            if codigo in (None, ""):
                continue
            estado = "Activo"
            if "estado_catalogo" in columnas:
                estado = str(hoja.cell(fila, columnas["estado_catalogo"]).value or "Activo").strip().title()
            if not incluir_inactivos and estado == "Inactivo":
                continue
            item = {"fila": fila, "estado": estado}
            for campo in CAMPOS:
                item[campo] = hoja.cell(fila, columnas[campo]).value
            # La UI y el resto de la app consumen estos nombres.
            item["codigo"] = str(item["codigo"]).strip()
            item["nombre"] = str(item["nombre"] or item["codigo"])
            item["categoria"] = str(item["categoria"] or "Sin categoría")
            for campo in ("precio_compra", "precio_venta", "min_stock"):
                item[campo] = float(item[campo] or 0)
            resultado.append(item)
        return resultado
    finally:
        libro.close()


def agregar_producto(ruta, datos):
    producto = _validar(datos)
    libro, hoja, columnas = _abrir(ruta)
    try:
        codigos = {
            str(hoja.cell(f, columnas["codigo"]).value).strip().casefold()
            for f in range(2, hoja.max_row + 1)
            if hoja.cell(f, columnas["codigo"]).value not in (None, "")
        }
        if producto["codigo"].casefold() in codigos:
            raise ValueError(f"Ya existe un producto con el código {producto['codigo']}.")
        fila = hoja.max_row + 1
        for campo in CAMPOS:
            hoja.cell(fila, columnas[campo]).value = producto[campo]
        if "estado_catalogo" in columnas:
            hoja.cell(fila, columnas["estado_catalogo"]).value = "Activo"
        _guardar_atomico(libro, ruta)
        return producto
    except Exception:
        libro.close()
        raise


def actualizar_producto(ruta, codigo, datos):
    producto = _validar(datos)
    if producto["codigo"].casefold() != str(codigo).strip().casefold():
        raise ValueError("El código del producto no se puede cambiar desde esta pantalla.")
    libro, hoja, columnas = _abrir(ruta)
    try:
        fila_objetivo = None
        for fila in range(2, hoja.max_row + 1):
            valor = hoja.cell(fila, columnas["codigo"]).value
            if str(valor or "").strip().casefold() == str(codigo).strip().casefold():
                fila_objetivo = fila
                break
        if fila_objetivo is None:
            raise ValueError(f"No existe el producto {codigo}.")
        for campo in ("nombre", "categoria", "precio_compra", "precio_venta", "min_stock"):
            hoja.cell(fila_objetivo, columnas[campo]).value = producto[campo]
        _guardar_atomico(libro, ruta)
        return producto
    except Exception:
        libro.close()
        raise


def cambiar_estado_producto(ruta, codigo, activo):
    libro, hoja, columnas = _abrir(ruta)
    try:
        if "estado_catalogo" not in columnas:
            indice = hoja.max_column + 1
            hoja.cell(1, indice).value = "Estado catálogo"
            columnas["estado_catalogo"] = indice
        fila_objetivo = None
        for fila in range(2, hoja.max_row + 1):
            valor = hoja.cell(fila, columnas["codigo"]).value
            if str(valor or "").strip().casefold() == str(codigo).strip().casefold():
                fila_objetivo = fila
                break
        if fila_objetivo is None:
            raise ValueError(f"No existe el producto {codigo}.")
        hoja.cell(fila_objetivo, columnas["estado_catalogo"]).value = "Activo" if activo else "Inactivo"
        _guardar_atomico(libro, ruta)
    except Exception:
        libro.close()
        raise
