"""Ventas, notas de entrega y reversos integrados con el libro de movimientos SQLite."""
import sqlite3
from datetime import datetime
from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle

from movimientos import DB_PATH


def _conexion():
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(DB_PATH, timeout=15)
    conn.row_factory = sqlite3.Row
    conn.execute("""CREATE TABLE IF NOT EXISTS movimientos (
        id INTEGER PRIMARY KEY AUTOINCREMENT, origen TEXT NOT NULL,
        codigo TEXT NOT NULL, producto TEXT NOT NULL,
        tipo TEXT NOT NULL CHECK(tipo IN ('Entrada','Salida')),
        cantidad INTEGER NOT NULL CHECK(cantidad > 0),
        motivo TEXT NOT NULL, fecha TEXT NOT NULL)""")
    conn.execute("""CREATE TABLE IF NOT EXISTS ventas (
        id INTEGER PRIMARY KEY AUTOINCREMENT, numero TEXT UNIQUE,
        origen TEXT NOT NULL, cliente TEXT NOT NULL DEFAULT '',
        metodo_pago TEXT NOT NULL, subtotal REAL NOT NULL,
        descuento REAL NOT NULL DEFAULT 0, total REAL NOT NULL,
        estado TEXT NOT NULL DEFAULT 'Emitida', creada_en TEXT NOT NULL,
        anulada_en TEXT,
        moneda TEXT NOT NULL DEFAULT 'USD',
        tasa_cambio REAL NOT NULL DEFAULT 1)""")
    columnas_ventas = {row["name"] for row in conn.execute("PRAGMA table_info(ventas)")}
    if "moneda" not in columnas_ventas:
        conn.execute("ALTER TABLE ventas ADD COLUMN moneda TEXT NOT NULL DEFAULT 'USD'")
    if "tasa_cambio" not in columnas_ventas:
        conn.execute("ALTER TABLE ventas ADD COLUMN tasa_cambio REAL NOT NULL DEFAULT 1")
    conn.execute("""CREATE TABLE IF NOT EXISTS venta_detalles (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        venta_id INTEGER NOT NULL REFERENCES ventas(id),
        codigo TEXT NOT NULL, producto TEXT NOT NULL,
        cantidad INTEGER NOT NULL CHECK(cantidad > 0),
        precio_unitario REAL NOT NULL, subtotal REAL NOT NULL,
        descuento_porcentaje REAL NOT NULL DEFAULT 0,
        descuento_importe REAL NOT NULL DEFAULT 0,
        total_linea REAL NOT NULL DEFAULT 0)""")
    columnas_detalle = {row["name"] for row in conn.execute("PRAGMA table_info(venta_detalles)")}
    for nombre, definicion in {
        "descuento_porcentaje": "REAL NOT NULL DEFAULT 0",
        "descuento_importe": "REAL NOT NULL DEFAULT 0",
        "total_linea": "REAL NOT NULL DEFAULT 0",
    }.items():
        if nombre not in columnas_detalle:
            conn.execute(f"ALTER TABLE venta_detalles ADD COLUMN {nombre} {definicion}")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_ventas_origen_fecha ON ventas(origen, creada_en)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_venta_detalles_venta ON venta_detalles(venta_id)")
    conn.commit()
    return conn


def _dinero(valor, campo):
    try:
        numero = round(float(str(valor).strip().replace(",", ".")), 2)
    except (TypeError, ValueError):
        raise ValueError(f"{campo} debe ser un importe numérico.")
    if numero < 0:
        raise ValueError(f"{campo} no puede ser negativo.")
    return numero


def crear_venta(origen, productos, items, cliente="", metodo_pago="Efectivo", moneda="USD", tasa_cambio=1, descuento=0):
    """Registra una nota de entrega y sus salidas de stock en una sola transacción."""
    origen = str(Path(origen).resolve())
    metodo_pago = str(metodo_pago or "").strip()
    if not metodo_pago:
        raise ValueError("Selecciona un método de pago.")
    if not items:
        raise ValueError("Agrega al menos un producto a la venta.")
    moneda = str(moneda or "USD").upper()
    if moneda not in ("USD", "BS"):
        raise ValueError("La modalidad debe ser USD o BS.")
    tasa_cambio = _dinero(tasa_cambio, "La tasa de cambio")
    if tasa_cambio <= 0:
        raise ValueError("La tasa de cambio debe ser mayor que cero.")
    if moneda == "BS" and _dinero(descuento, "El descuento") > 0:
        raise ValueError("Los descuentos solo están disponibles en modalidad divisas (USD).")
    catalogo = {str(p.get("codigo")): p for p in productos}
    cantidades = {}
    descuentos_por_codigo = {}
    for item in items:
        codigo = str(item.get("codigo", "")).strip()
        try:
            cantidad = int(item.get("cantidad", 0))
        except (TypeError, ValueError):
            raise ValueError("La cantidad de cada producto debe ser un entero.")
        if cantidad <= 0:
            raise ValueError("La cantidad debe ser mayor que cero.")
        if codigo not in catalogo:
            raise ValueError(f"El producto {codigo or '(sin código)'} ya no está disponible.")
        cantidades[codigo] = cantidades.get(codigo, 0) + cantidad
        descuentos_por_codigo[codigo] = item.get("descuento_porcentaje", 0)

    conn = _conexion()
    try:
        conn.execute("BEGIN IMMEDIATE")
        ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        lineas = []
        subtotal = 0.0
        for codigo, cantidad in cantidades.items():
            producto = catalogo[codigo]
            base = int(float(producto.get("stock_excel", producto.get("stock", 0)) or 0))
            ajustes = conn.execute("""SELECT COALESCE(SUM(CASE WHEN tipo='Entrada' THEN cantidad ELSE -cantidad END),0)
                FROM movimientos WHERE origen=? AND codigo=?""", (origen, codigo)).fetchone()[0]
            disponible = base + int(ajustes or 0)
            if cantidad > disponible:
                raise ValueError(f"Stock insuficiente para {producto.get('nombre', codigo)}. Disponible: {disponible}.")
            precio = _dinero(producto.get("precio_venta", 0), "El precio de venta")
            base_linea = round(precio * cantidad, 2)
            porcentaje = _dinero(descuentos_por_codigo.get(codigo, 0), "El descuento del producto")
            if porcentaje > 100:
                raise ValueError("El descuento por producto no puede superar el 100%.")
            if moneda == "BS" and porcentaje > 0:
                raise ValueError("Los descuentos por producto solo están disponibles en modalidad divisas (USD).")
            descuento_linea = round(base_linea * porcentaje / 100, 2)
            total_linea = round(base_linea - descuento_linea, 2)
            subtotal += base_linea
            lineas.append({"codigo": codigo, "producto": str(producto.get("nombre") or codigo),
                           "cantidad": cantidad, "precio_unitario": precio, "subtotal": base_linea,
                           "descuento_porcentaje": porcentaje, "descuento_importe": descuento_linea,
                           "total_linea": total_linea})
        subtotal = round(subtotal, 2)
        if _dinero(descuento, "El descuento") > 0:
            raise ValueError("El descuento global fue retirado. Aplica el descuento a cada producto.")
        descuento_total = round(sum(x["descuento_importe"] for x in lineas), 2)
        total = round(sum(x["total_linea"] for x in lineas), 2)
        cursor = conn.execute("""INSERT INTO ventas
            (origen,cliente,metodo_pago,subtotal,descuento,total,estado,creada_en,moneda,tasa_cambio)
            VALUES(?,?,?,?,?,?, 'Emitida', ?, ?, ?)""",
            (origen, str(cliente or "").strip(), metodo_pago, subtotal, descuento_total, total,
             ahora, moneda, tasa_cambio))
        venta_id = cursor.lastrowid
        numero = f"NDE-{datetime.now():%Y%m%d}-{venta_id:06d}"
        conn.execute("UPDATE ventas SET numero=? WHERE id=?", (numero, venta_id))
        for linea in lineas:
            conn.execute("""INSERT INTO venta_detalles
                (venta_id,codigo,producto,cantidad,precio_unitario,subtotal,
                 descuento_porcentaje,descuento_importe,total_linea)
                VALUES(?,?,?,?,?,?,?,?,?)""",
                (venta_id, linea["codigo"], linea["producto"], linea["cantidad"],
                 linea["precio_unitario"], linea["subtotal"], linea["descuento_porcentaje"],
                 linea["descuento_importe"], linea["total_linea"]))
            conn.execute("""INSERT INTO movimientos
                (origen,codigo,producto,tipo,cantidad,motivo,fecha)
                VALUES(?,?,?,'Salida',?,?,?)""",
                (origen, linea["codigo"], linea["producto"], linea["cantidad"], f"Nota de entrega {numero}", ahora))
        conn.commit()
        return obtener_venta_detalle(venta_id, conn=conn)
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def obtener_venta_detalle(venta_id, conn=None):
    propia = conn is None
    conn = conn or _conexion()
    try:
        venta = conn.execute("SELECT * FROM ventas WHERE id=?", (int(venta_id),)).fetchone()
        if not venta:
            raise ValueError("No se encontró la nota de entrega solicitada.")
        resultado = dict(venta)
        resultado["items"] = [dict(r) for r in conn.execute(
            "SELECT * FROM venta_detalles WHERE venta_id=? ORDER BY id", (int(venta_id),)).fetchall()]
        return resultado
    finally:
        if propia:
            conn.close()


def listar_ventas(origen, fecha_desde=None, fecha_hasta=None, limite=1000):
    conn = _conexion()
    try:
        sql = "SELECT * FROM ventas WHERE origen=?"
        params = [str(Path(origen).resolve())]
        if fecha_desde:
            sql += " AND substr(creada_en,1,10)>=?"
            params.append(str(fecha_desde))
        if fecha_hasta:
            sql += " AND substr(creada_en,1,10)<=?"
            params.append(str(fecha_hasta))
        sql += " ORDER BY id DESC LIMIT ?"
        params.append(int(limite))
        return [dict(r) for r in conn.execute(sql, params).fetchall()]
    finally:
        conn.close()


def anular_venta(venta_id):
    """Anula una nota de entrega emitida y repone el stock una sola vez."""
    conn = _conexion()
    try:
        conn.execute("BEGIN IMMEDIATE")
        venta = conn.execute("SELECT * FROM ventas WHERE id=?", (int(venta_id),)).fetchone()
        if not venta:
            raise ValueError("No se encontró la nota de entrega.")
        if venta["estado"] != "Emitida":
            raise ValueError("Esta nota de entrega ya está anulada.")
        ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        detalles = conn.execute("SELECT * FROM venta_detalles WHERE venta_id=?", (int(venta_id),)).fetchall()
        for item in detalles:
            conn.execute("""INSERT INTO movimientos
                (origen,codigo,producto,tipo,cantidad,motivo,fecha)
                VALUES(?,?,?,'Entrada',?,?,?)""",
                (venta["origen"], item["codigo"], item["producto"], item["cantidad"],
                 f"Anulación {venta['numero']}", ahora))
        conn.execute("UPDATE ventas SET estado='Anulada', anulada_en=? WHERE id=?",
                     (ahora, int(venta_id)))
        conn.commit()
        return obtener_venta_detalle(venta_id, conn=conn)
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def generar_nota_entrega_pdf(venta, destino):
    """Emite una nota de entrega PDF con importes y datos guardados al momento de la venta."""
    destino = Path(destino)
    destino.parent.mkdir(parents=True, exist_ok=True)
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="TCMuted", parent=styles["Normal"],
                              textColor=colors.HexColor("#64748B"), fontSize=9))
    doc = SimpleDocTemplate(str(destino), pagesize=A4, rightMargin=18*mm,
                            leftMargin=18*mm, topMargin=18*mm, bottomMargin=18*mm)
    story = [
        Paragraph("<font color='#2563EB'><b>TERMICOUD</b></font> <b>AUTOREPORT</b>", styles["Heading2"]),
        Paragraph("NOTA DE ENTREGA", styles["Title"]),
        Paragraph(f"<b>Número:</b> {venta['numero']} &nbsp;&nbsp; <b>Fecha:</b> {venta['creada_en']}", styles["Normal"]),
        Paragraph(f"<b>Cliente:</b> {venta.get('cliente') or 'Consumidor final'} &nbsp;&nbsp; <b>Pago:</b> {venta['metodo_pago']}", styles["Normal"]),
        Paragraph(f"<b>Estado:</b> {venta['estado']} &nbsp;&nbsp; <b>Moneda:</b> {venta.get('moneda', 'USD')}", styles["Normal"]), Spacer(1, 10*mm)]
    moneda = venta.get("moneda", "USD")
    tasa = float(venta.get("tasa_cambio", 1) or 1)
    factor = 1 if moneda == "USD" else tasa
    simbolo = "USD" if moneda == "USD" else "Bs."
    datos = [["Código", "Descripción", "Cant.", "Precio unit.", "Desc. % / importe", "Neto"]]
    for item in venta["items"]:
        rebaja = float(item.get("descuento_importe", 0)) * factor
        neto = float(item.get("total_linea") or item["subtotal"]) * factor
        datos.append([item["codigo"], item["producto"], str(item["cantidad"]),
                      f"{simbolo} {item['precio_unitario'] * factor:,.2f}",
                      f"{item.get('descuento_porcentaje', 0):.1f}% / {simbolo} {rebaja:,.2f}",
                      f"{simbolo} {neto:,.2f}"])
    tabla = Table(datos, repeatRows=1, colWidths=[20*mm, 45*mm, 12*mm, 25*mm, 38*mm, 26*mm])
    tabla.setStyle(TableStyle([
        ("BACKGROUND",(0,0),(-1,0),colors.HexColor("#17243A")), ("TEXTCOLOR",(0,0),(-1,0),colors.white),
        ("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"), ("GRID",(0,0),(-1,-1),.4,colors.HexColor("#DCE5F2")),
        ("ROWBACKGROUNDS",(0,1),(-1,-1),[colors.white,colors.HexColor("#F4F7FC")]),
        ("ALIGN",(2,1),(-1,-1),"RIGHT"), ("FONTSIZE",(0,0),(-1,-1),8),
        ("TOPPADDING",(0,0),(-1,-1),8), ("BOTTOMPADDING",(0,0),(-1,-1),8)]))
    story += [tabla, Spacer(1, 8*mm)]
    resumen = [["Subtotal", f"{simbolo} {venta['subtotal'] * factor:,.2f}"],
               ["Descuentos por producto", f"-{simbolo} {venta['descuento'] * factor:,.2f}"],
               ["TOTAL", f"{simbolo} {venta['total'] * factor:,.2f}"]]
    if moneda == "BS":
        resumen.insert(0, ["Tasa de cambio", f"1 USD = {tasa:,.4f} Bs."])
    totales = Table(resumen, colWidths=[42*mm, 35*mm], hAlign="RIGHT")
    totales.setStyle(TableStyle([
        ("ALIGN",(1,0),(1,-1),"RIGHT"), ("FONTNAME",(0,0),(-1,-1),"Helvetica"),
        ("FONTNAME",(0,-1),(-1,-1),"Helvetica-Bold"), ("FONTSIZE",(0,-1),(-1,-1),12),
        ("TEXTCOLOR",(0,-1),(-1,-1),colors.HexColor("#2563EB")),
        ("LINEABOVE",(0,-1),(-1,-1),1,colors.HexColor("#2563EB")),
        ("TOPPADDING",(0,0),(-1,-1),5), ("BOTTOMPADDING",(0,0),(-1,-1),5)]))
    story += [totales, Spacer(1, 18*mm), Paragraph("ENTREGA", styles["Heading3"]), Spacer(1, 12*mm), Paragraph("______________________________        ______________________________", styles["Normal"]), Paragraph("Firma quien entrega                              Firma quien recibe", styles["TCMuted"]), Spacer(1, 10*mm), Paragraph("Documento de control interno de mercancía. No constituye factura fiscal.", styles["TCMuted"])]
    doc.build(story)
    return destino


# Alias temporal para compatibilidad con integraciones anteriores.
generar_factura_pdf = generar_nota_entrega_pdf
