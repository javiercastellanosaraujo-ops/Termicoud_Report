import sys

from pathlib import Path
from datetime import datetime
from openpyxl import load_workbook
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
    PageBreak
)

BASE_DIR = (Path(sys.executable).resolve().parent if getattr(sys, "frozen", False)
            else Path(__file__).resolve().parent.parent)
EXCEL_FILE = BASE_DIR / "data" / "inventario.xlsx"
REPORTS_DIR = BASE_DIR / "reports"


def normalizar_encabezado(valor):
    """Convierte encabezados conocidos a los nombres internos de AutoReport."""
    import unicodedata
    if valor is None:
        return ""
    texto = str(valor).strip().lower()
    texto = "".join(
        c for c in unicodedata.normalize("NFKD", texto)
        if not unicodedata.combining(c)
    )
    texto = texto.replace("_", " ").replace("-", " ")
    texto = " ".join(texto.split())

    equivalencias = {
        "codigo": "codigo", "sku": "codigo", "id producto": "codigo",
        "nombre": "nombre", "producto": "nombre", "descripcion": "nombre",
        "categoria": "categoria", "familia": "categoria",
        "precio compra": "precio_compra", "costo": "precio_compra",
        "costo usd": "precio_compra", "costo (usd)": "precio_compra", "precio de compra": "precio_compra",
        "precio venta": "precio_venta", "precio venta usd": "precio_venta",
        "precio venta (usd)": "precio_venta", "precio de venta": "precio_venta", "pvp": "precio_venta",
        "stock": "stock", "existencias": "stock", "cantidad": "stock",
        "stock minimo": "min_stock", "minimo": "min_stock",
        "stock min": "min_stock", "min stock": "min_stock",
        "estado": "estado", "estatus": "estado", "status": "estado",
        "estado catalogo": "estado_catalogo", "estado producto": "estado_catalogo",
        "estatus catalogo": "estado_catalogo", "status catalogo": "estado_catalogo",
    }
    return equivalencias.get(texto, texto.replace(" ", "_"))


def cargar_excel(ruta):
    """Lee Excel y adapta encabezados habituales al esquema interno."""
    ruta = Path(ruta)
    if not ruta.exists():
        raise FileNotFoundError(f"No se encontró el archivo: {ruta}")

    libro = load_workbook(ruta, data_only=True, read_only=True)
    requeridos = {"codigo", "nombre", "categoria", "precio_compra",
                  "precio_venta", "stock", "min_stock"}
    hoja_valida = None
    encabezados_normalizados = None

    for hoja in libro.worksheets:
        primera_fila = next(hoja.iter_rows(min_row=1, max_row=1, values_only=True), ())
        encabezados = [normalizar_encabezado(v) for v in primera_fila]
        if requeridos.issubset(set(encabezados)):
            hoja_valida = hoja
            encabezados_normalizados = encabezados
            break

    if hoja_valida is None:
        libro.close()
        raise ValueError(
            "No se encontraron las columnas necesarias. Se requieren: "
            "Código/SKU, Producto, Categoría, Costo/Precio compra, "
            "Precio venta, Stock y Stock mínimo."
        )

    productos = []
    for fila in hoja_valida.iter_rows(min_row=2, values_only=True):
        registro = dict(zip(encabezados_normalizados, fila))
        if not registro.get("codigo"):
            continue
        # Los productos desactivados permanecen en el Excel como historial,
        # pero dejan de participar en el inventario operativo.
        estado_catalogo = registro.get("estado_catalogo")
        # Compatibilidad con hojas antiguas: "Estado" solo controla el catálogo
        # si no contiene fórmulas ni estados operativos como Agotado/Stock bajo.
        if estado_catalogo is None:
            estado_legacy = str(registro.get("estado") or "").strip().casefold()
            if estado_legacy in ("activo", "inactivo"):
                estado_catalogo = estado_legacy
        if str(estado_catalogo or "activo").strip().casefold() == "inactivo":
            continue
        # Los campos opcionales se mantienen compatibles con los cálculos y PDF.
        registro["categoria"] = registro.get("categoria") or "Sin categoría"
        for campo in ("precio_compra", "precio_venta", "stock", "min_stock"):
            valor = registro.get(campo)
            if valor in (None, ""):
                registro[campo] = 0
        registro["nombre"] = registro.get("nombre") or str(registro["codigo"])
        productos.append(registro)

    libro.close()
    if not productos:
        raise ValueError("El Excel tiene encabezados válidos, pero no contiene productos.")
    return productos


def cargar_inventario():
    return cargar_excel(EXCEL_FILE)


def calcular_metricas(productos):
    """Calcula valoración y rentabilidad potencial del inventario actual."""
    total_productos = len(productos)
    unidades = sum(int(p.get("stock") or 0) for p in productos)
    valor_compra = sum(float(p.get("precio_compra") or 0) * int(p.get("stock") or 0) for p in productos)
    valor_venta = sum(float(p.get("precio_venta") or 0) * int(p.get("stock") or 0) for p in productos)
    ganancia_potencial = valor_venta - valor_compra
    margen_ganancia = ganancia_potencial / valor_venta * 100 if valor_venta > 0 else 0
    bajo_stock = [p for p in productos if int(p.get("stock") or 0) <= int(p.get("min_stock") or 0)]

    rentabilidad_productos = []
    productos_margen_negativo = []
    categorias_dict = {}
    for p in productos:
        stock = int(p.get("stock") or 0)
        compra = float(p.get("precio_compra") or 0)
        venta = float(p.get("precio_venta") or 0)
        ganancia_unitaria = venta - compra
        margen_producto = ganancia_unitaria / venta * 100 if venta > 0 else 0
        ganancia_stock = ganancia_unitaria * stock
        valor_compra_producto = compra * stock
        valor_venta_producto = venta * stock
        item = {
            "codigo": p.get("codigo", ""), "nombre": p.get("nombre", ""),
            "categoria": p.get("categoria") or "Sin categoría", "stock": stock,
            "precio_compra": compra, "precio_venta": venta,
            "ganancia_unitaria": ganancia_unitaria, "margen": margen_producto,
            "ganancia": ganancia_stock, "valor_compra": valor_compra_producto,
            "valor_venta": valor_venta_producto,
        }
        rentabilidad_productos.append(item)
        if ganancia_unitaria < 0:
            productos_margen_negativo.append(item.copy())
        categoria = item["categoria"]
        resumen = categorias_dict.setdefault(categoria, {
            "categoria": categoria, "productos": 0, "unidades": 0,
            "valor_compra": 0.0, "valor_venta": 0.0, "ganancia": 0.0
        })
        resumen["productos"] += 1
        resumen["unidades"] += stock
        resumen["valor_compra"] += valor_compra_producto
        resumen["valor_venta"] += valor_venta_producto
        resumen["ganancia"] += ganancia_stock

    for resumen in categorias_dict.values():
        resumen["margen"] = resumen["ganancia"] / resumen["valor_venta"] * 100 if resumen["valor_venta"] > 0 else 0

    productos_mas_rentables = sorted(rentabilidad_productos, key=lambda p: p["ganancia"], reverse=True)[:10]
    productos_menos_rentables = sorted(rentabilidad_productos, key=lambda p: p["ganancia"])[:10]
    categorias_rentabilidad = sorted(categorias_dict.values(), key=lambda c: c["ganancia"], reverse=True)
    productos_margen_negativo.sort(key=lambda p: p["ganancia_unitaria"])
    return {
        "total_productos": total_productos, "unidades": unidades,
        "valor_compra": valor_compra, "valor_venta": valor_venta,
        "ganancia_potencial": ganancia_potencial, "margen_ganancia": margen_ganancia,
        "bajo_stock": bajo_stock, "productos_mas_rentables": productos_mas_rentables,
        "productos_menos_rentables": productos_menos_rentables,
        "productos_margen_negativo": productos_margen_negativo,
        "categorias_rentabilidad": categorias_rentabilidad,
        "cantidad_margen_negativo": len(productos_margen_negativo),
        "cantidad_categorias": len(categorias_rentabilidad),
    }


def generar_recomendaciones(productos, metricas):
    """Genera acciones sugeridas basadas en reglas verificables del inventario."""
    recomendaciones = []
    for producto in metricas.get("bajo_stock", []):
        stock = int(producto.get("stock") or 0)
        minimo = int(producto.get("min_stock") or 0)
        faltante = max(minimo - stock, 0)
        if stock <= 0:
            accion = f"Priorizar reposición. Producto agotado; mínimo configurado: {minimo} unidades."
            prioridad = "Crítica"
            motivo = "Agotado"
        elif faltante > 0:
            accion = f"Reponer al menos {faltante} unidades para recuperar el mínimo configurado ({minimo})."
            prioridad = "Alta"
            motivo = "Stock bajo"
        else:
            accion = f"Revisar pronto la reposición: el stock ({stock}) está justo en el mínimo configurado."
            prioridad = "Alta"
            motivo = "Stock en el umbral"
        recomendaciones.append({"prioridad": prioridad, "codigo": str(producto.get("codigo", "")),
            "producto": str(producto.get("nombre", "")), "motivo": motivo, "accion": accion})
    for producto in metricas.get("productos_margen_negativo", []):
        costo = float(producto.get("precio_compra") or 0)
        venta = float(producto.get("precio_venta") or 0)
        recomendaciones.append({"prioridad": "Alta", "codigo": str(producto.get("codigo", "")),
            "producto": str(producto.get("nombre", "")), "motivo": "Venta inferior al costo",
            "accion": f"Revisar el precio de venta ({venta:,.2f}); está por debajo del costo ({costo:,.2f}). Evaluar un precio que cubra el costo."})
    orden = {"Crítica": 0, "Alta": 1}
    recomendaciones.sort(key=lambda r: (orden.get(r["prioridad"], 9), r["motivo"], r["producto"]))
    return recomendaciones

def generar_pdf(productos, metricas):
    """Genera un informe PDF ejecutivo con gráficos, rentabilidad y alertas persistidas."""
    from reportlab.lib.units import mm
    from reportlab.platypus import KeepTogether, HRFlowable
    from reportlab.pdfbase.pdfmetrics import stringWidth
    from reportlab.graphics.shapes import Drawing, Rect, String
    from html import escape

    try:
        from alertas import listar_alertas, obtener_resumen
        alertas_reales = listar_alertas("Todas")
        resumen_alertas = obtener_resumen()
    except Exception:
        alertas_reales = []
        resumen_alertas = {"activas": 0, "atendidas": 0, "criticas": 0, "resueltas": 0}

    REPORTS_DIR.mkdir(exist_ok=True)
    ahora = datetime.now()
    fecha_archivo = ahora.strftime("%Y%m%d_%H%M%S")
    archivo_pdf = REPORTS_DIR / f"reporte_inventario_{fecha_archivo}.pdf"

    # Paleta Termicoud: navy, azul eléctrico y violeta.
    NAVY = colors.HexColor("#101B2D")
    NAVY_2 = colors.HexColor("#172B4D")
    BLUE = colors.HexColor("#2563EB")
    BLUE_LIGHT = colors.HexColor("#EFF6FF")
    PURPLE = colors.HexColor("#7C3AED")
    GREEN = colors.HexColor("#059669")
    GREEN_LIGHT = colors.HexColor("#ECFDF5")
    AMBER = colors.HexColor("#D97706")
    AMBER_LIGHT = colors.HexColor("#FFFBEB")
    RED = colors.HexColor("#DC2626")
    RED_LIGHT = colors.HexColor("#FEF2F2")
    INK = colors.HexColor("#1E293B")
    MUTED = colors.HexColor("#64748B")
    LINE = colors.HexColor("#DCE4EF")
    PALE = colors.HexColor("#F5F8FC")
    WHITE = colors.white

    page_size = landscape(A4)
    left = right = 16 * mm
    top = 23 * mm
    bottom = 17 * mm
    ancho_util = page_size[0] - left - right

    def dibujar_marco(canvas, doc):
        canvas.saveState()
        w, h = page_size
        # Banda superior y línea de marca.
        canvas.setFillColor(NAVY)
        canvas.rect(0, h - 8 * mm, w, 8 * mm, fill=1, stroke=0)
        canvas.setFillColor(BLUE)
        canvas.rect(0, h - 8 * mm, 48 * mm, 1.4 * mm, fill=1, stroke=0)
        # Pie discreto.
        canvas.setStrokeColor(LINE)
        canvas.setLineWidth(0.6)
        canvas.line(left, 12 * mm, w - right, 12 * mm)
        canvas.setFont("Helvetica", 7.5)
        canvas.setFillColor(MUTED)
        canvas.drawString(left, 7.5 * mm, "TERMICOUD AUTOREPORT  |  Tecnología que trabaja por ti")
        canvas.drawRightString(w - right, 7.5 * mm, f"Página {doc.page}")
        canvas.restoreState()

    documento = SimpleDocTemplate(
        str(archivo_pdf), pagesize=page_size,
        rightMargin=right, leftMargin=left,
        topMargin=top, bottomMargin=bottom,
        title="Reporte de inventario - Termicoud AutoReport",
        author="Termicoud",
        subject="Análisis de inventario y rentabilidad"
    )

    estilos = getSampleStyleSheet()
    estilos.add(ParagraphStyle(
        name="TCoverTitle", fontName="Helvetica-Bold", fontSize=25,
        leading=29, textColor=NAVY, spaceAfter=5
    ))
    estilos.add(ParagraphStyle(
        name="TSubtitle", fontName="Helvetica", fontSize=10,
        leading=14, textColor=MUTED
    ))
    estilos.add(ParagraphStyle(
        name="TSection", fontName="Helvetica-Bold", fontSize=13,
        leading=16, textColor=NAVY, spaceBefore=7, spaceAfter=6,
        keepWithNext=True
    ))
    estilos.add(ParagraphStyle(
        name="TBodySmall", fontName="Helvetica", fontSize=8,
        leading=11, textColor=INK
    ))
    estilos.add(ParagraphStyle(
        name="TCell", fontName="Helvetica", fontSize=7,
        leading=8.2, textColor=INK, wordWrap="CJK"
    ))
    estilos.add(ParagraphStyle(
        name="TCellHeader", fontName="Helvetica-Bold", fontSize=7,
        leading=8, textColor=WHITE, alignment=0
    ))
    estilos.add(ParagraphStyle(
        name="TKpiLabel", fontName="Helvetica", fontSize=7.5,
        leading=9, textColor=MUTED
    ))
    estilos.add(ParagraphStyle(
        name="TKpiValue", fontName="Helvetica-Bold", fontSize=15,
        leading=18, textColor=NAVY
    ))

    def moneda(valor):
        return f"${float(valor or 0):,.2f}"

    def tabla_estilo(encabezado=True, tam=7, padding=5):
        comandos = [
            ("GRID", (0, 0), (-1, -1), 0.35, LINE),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [WHITE, PALE]),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING", (0, 0), (-1, -1), 6),
            ("RIGHTPADDING", (0, 0), (-1, -1), 6),
            ("TOPPADDING", (0, 0), (-1, -1), padding),
            ("BOTTOMPADDING", (0, 0), (-1, -1), padding),
            ("FONTSIZE", (0, 0), (-1, -1), tam),
        ]
        if encabezado:
            comandos += [
                ("BACKGROUND", (0, 0), (-1, 0), NAVY_2),
                ("TEXTCOLOR", (0, 0), (-1, 0), WHITE),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("TOPPADDING", (0, 0), (-1, 0), 8),
                ("BOTTOMPADDING", (0, 0), (-1, 0), 8),
            ]
        return TableStyle(comandos)

    def celda(texto, estilo="TCell"):
        return Paragraph(str(texto), estilos[estilo])

    elementos = []

    # PORTADA / RESUMEN EJECUTIVO
    marca = Table([[Paragraph(
        '<font color="#2563EB"><b>●</b></font> '
        '<font color="#101B2D"><b>TERMICOUD</b></font> '
        '<font color="#7C3AED"><b>AUTOREPORT</b></font>',
        ParagraphStyle("TBrand", fontName="Helvetica", fontSize=10, leading=13)
    ), Paragraph(
        f'<font color="#64748B">REPORTE GENERADO</font><br/>'
        f'<b>{ahora.strftime("%d/%m/%Y · %H:%M")}</b>',
        ParagraphStyle("TDate", fontName="Helvetica", fontSize=8, leading=11,
                       alignment=2, textColor=INK)
    )]], colWidths=[ancho_util * .58, ancho_util * .42])
    marca.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), BLUE_LIGHT),
        ("BOX", (0, 0), (-1, -1), 0.6, LINE),
        ("LEFTPADDING", (0, 0), (-1, -1), 12),
        ("RIGHTPADDING", (0, 0), (-1, -1), 12),
        ("TOPPADDING", (0, 0), (-1, -1), 10),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 10),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
    ]))
    elementos += [marca, Spacer(1, 12)]
    elementos.append(Paragraph("Reporte de inventario", estilos["TCoverTitle"]))
    elementos.append(Paragraph(
        "Resumen ejecutivo de existencias, valoración y oportunidades de rentabilidad.",
        estilos["TSubtitle"]
    ))
    elementos.append(Spacer(1, 14))

    productos_agotados = [p for p in productos if int(p.get("stock") or 0) <= 0]
    productos_stock_bajo = [
        p for p in metricas["bajo_stock"] if int(p.get("stock") or 0) > 0
    ]
    total_atencion = len(metricas["bajo_stock"])

    kpis = [
        ("PRODUCTOS", f'{metricas["total_productos"]:,}', BLUE, BLUE_LIGHT),
        ("UNIDADES EN STOCK", f'{metricas["unidades"]:,}', NAVY, PALE),
        ("VALOR DE COMPRA", moneda(metricas["valor_compra"]), PURPLE, colors.HexColor("#F5F3FF")),
        ("VENTA POTENCIAL", moneda(metricas["valor_venta"]), BLUE, BLUE_LIGHT),
        ("GANANCIA POTENCIAL", moneda(metricas["ganancia_potencial"]), GREEN, GREEN_LIGHT),
        ("MARGEN POTENCIAL", f'{metricas.get("margen_ganancia", 0):.2f}%', PURPLE, colors.HexColor("#F5F3FF")),
        ("STOCK BAJO", f'{len(productos_stock_bajo):,}', AMBER, AMBER_LIGHT),
        ("AGOTADOS", f'{len(productos_agotados):,}', RED, RED_LIGHT),
    ]
    tarjetas = []
    for etiqueta, valor, color_valor, fondo in kpis:
        contenido = [
            Paragraph(etiqueta, estilos["TKpiLabel"]),
            Paragraph(f'<font color="{color_valor.hexval()}"><b>{valor}</b></font>', estilos["TKpiValue"])
        ]
        tarjeta = Table([[contenido]], colWidths=[(ancho_util - 3 * 8) / 4])
        tarjeta.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), fondo),
            ("BOX", (0, 0), (-1, -1), 0.6, LINE),
            ("LINEBEFORE", (0, 0), (0, -1), 2.2, color_valor),
            ("LEFTPADDING", (0, 0), (-1, -1), 8),
            ("RIGHTPADDING", (0, 0), (-1, -1), 5),
            ("TOPPADDING", (0, 0), (-1, -1), 9),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 9),
        ]))
        tarjetas.append(tarjeta)
    fila1 = Table([tarjetas[:4]], colWidths=[ancho_util / 4] * 4)
    fila2 = Table([tarjetas[4:]], colWidths=[ancho_util / 4] * 4)
    for t in (fila1, fila2):
        t.setStyle(TableStyle([
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), 0),
            ("RIGHTPADDING", (0, 0), (-1, -1), 6),
            ("TOPPADDING", (0, 0), (-1, -1), 0),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
        ]))
    elementos += [fila1, Spacer(1, 7), fila2, Spacer(1, 10)]

    # RESUMEN DE PRODUCTOS QUE REQUIEREN ATENCIÓN
    elementos.append(Paragraph("Productos que requieren atención", estilos["TSection"]))
    elementos.append(Paragraph(
        f"Se detectaron <b>{total_atencion:,}</b> productos con existencias iguales o inferiores al mínimo: "
        f"<b>{len(productos_stock_bajo):,}</b> con stock bajo y <b>{len(productos_agotados):,}</b> agotados.",
        estilos["TBodySmall"]
    ))
    elementos.append(Spacer(1, 6))

    prioridad = sorted(
        metricas["bajo_stock"],
        key=lambda p: (
            0 if int(p.get("stock") or 0) <= 0 else 1,
            int(p.get("stock") or 0) - int(p.get("min_stock") or 0)
        )
    )
    atencion = [["CÓDIGO", "PRODUCTO", "CATEGORÍA", "STOCK", "MÍNIMO", "DIFERENCIA", "SITUACIÓN"]]
    for item in prioridad[:6]:
        stock = int(item.get("stock") or 0)
        minimo = int(item.get("min_stock") or 0)
        situacion = "Agotado" if stock <= 0 else "Stock bajo"
        atencion.append([
            celda(item.get("codigo", "—")), celda(item.get("nombre", "—")),
            celda(item.get("categoria", "—")), str(stock), str(minimo),
            str(max(minimo - stock, 0)), situacion
        ])
    if len(atencion) == 1:
        atencion.append(["—", "No hay productos que requieran atención", "—", "—", "—", "—", "Correcto"])
    tabla_atencion = Table(
        atencion, repeatRows=1,
        colWidths=[ancho_util*.12, ancho_util*.25, ancho_util*.17,
                   ancho_util*.09, ancho_util*.09, ancho_util*.12, ancho_util*.16]
    )
    tabla_atencion.setStyle(tabla_estilo(padding=4))
    for idx, item in enumerate(atencion[1:], start=1):
        color_estado = RED if item[-1] == "Agotado" else AMBER
        tabla_atencion.setStyle(TableStyle([
            ("TEXTCOLOR", (6, idx), (6, idx), color_estado),
            ("FONTNAME", (6, idx), (6, idx), "Helvetica-Bold")
        ]))
    elementos.append(tabla_atencion)
    if total_atencion > 6:
        elementos.append(Spacer(1, 4))
        elementos.append(Paragraph(
            f"Se muestran 6 de {total_atencion:,} productos. Consulta la sección "
            "'Alertas de inventario' para ver el listado completo.",
            estilos["TBodySmall"]
        ))

    elementos.append(Spacer(1, 8))
    nota_ejecutiva = Table([[
        Paragraph(
            f"Margen potencial estimado: <b>{metricas.get('margen_ganancia', 0):.2f}%</b>. "
            "Los valores de venta y ganancia son proyecciones calculadas con los precios "
            "y existencias actuales; no representan ventas realizadas.",
            estilos["TBodySmall"]
        )
    ]], colWidths=[ancho_util])
    nota_ejecutiva.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), BLUE_LIGHT),
        ("BOX", (0, 0), (-1, -1), 0.5, LINE),
        ("LINEBEFORE", (0, 0), (0, -1), 2.5, BLUE),
        ("LEFTPADDING", (0, 0), (-1, -1), 9),
        ("RIGHTPADDING", (0, 0), (-1, -1), 9),
        ("TOPPADDING", (0, 0), (-1, -1), 7),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
    ]))
    elementos.append(nota_ejecutiva)

    # RECOMENDACIONES AUTOMÁTICAS
    recomendaciones = generar_recomendaciones(productos, metricas)
    elementos.append(PageBreak())
    elementos.append(Paragraph("Recomendaciones automáticas", estilos["TCoverTitle"]))
    elementos.append(Paragraph("Acciones sugeridas a partir del stock, mínimos configurados y precios registrados.", estilos["TSubtitle"]))
    elementos.append(Spacer(1, 12))
    if recomendaciones:
        elementos.append(Paragraph(f"Se identificaron <b>{len(recomendaciones):,}</b> situaciones que requieren revisión. Las reposiciones se calculan para recuperar el mínimo definido en el Excel.", estilos["TBodySmall"]))
        elementos.append(Spacer(1, 8))
        datos_recomendaciones = [["PRIORIDAD", "PRODUCTO", "HALLAZGO", "ACCIÓN RECOMENDADA"]]
        for rec in recomendaciones:
            datos_recomendaciones.append([rec["prioridad"], celda(escape(rec["codigo"] + " · " + rec["producto"])), celda(escape(rec["motivo"])), celda(escape(rec["accion"]))])
        tabla_recomendaciones = Table(datos_recomendaciones, repeatRows=1, colWidths=[ancho_util*.12, ancho_util*.22, ancho_util*.18, ancho_util*.48])
        tabla_recomendaciones.setStyle(tabla_estilo(padding=6))
        for idx, rec in enumerate(recomendaciones, start=1):
            color_prioridad = RED if rec["prioridad"] == "Crítica" else AMBER
            fondo_prioridad = RED_LIGHT if rec["prioridad"] == "Crítica" else AMBER_LIGHT
            tabla_recomendaciones.setStyle(TableStyle([("TEXTCOLOR", (0, idx), (0, idx), color_prioridad), ("FONTNAME", (0, idx), (0, idx), "Helvetica-Bold"), ("BACKGROUND", (0, idx), (0, idx), fondo_prioridad), ("VALIGN", (0, idx), (-1, idx), "TOP")]))
        elementos.append(tabla_recomendaciones)
    else:
        elementos.append(Paragraph("<b>No se detectaron acciones correctivas prioritarias.</b> El inventario no presenta agotados, stock bajo ni precios inferiores al costo.", estilos["TBodySmall"]))
    elementos.append(Spacer(1, 12))
    elementos.append(Paragraph("<b>Nota:</b> recomendaciones orientativas basadas en los datos del archivo. No sustituyen la revisión de demanda, tiempos del proveedor, presupuesto ni políticas de compra.", estilos["TBodySmall"]))

    # Los gráficos pasan a la página siguiente para mantener limpio el resumen.
    elementos.append(PageBreak())

    # PANEL DE INDICADORES VISUALES
    elementos.append(Paragraph("Indicadores visuales del inventario", estilos["TSection"]))
    elementos.append(Paragraph("Distribución de existencias y contribución de las categorías a la ganancia potencial.", estilos["TBodySmall"]))
    elementos.append(Spacer(1, 8))
    estados_stock = [
        ("Disponibles", sum(1 for p in productos if int(p.get("stock") or 0) > int(p.get("min_stock") or 0)), GREEN),
        ("Stock bajo", sum(1 for p in productos if 0 < int(p.get("stock") or 0) <= int(p.get("min_stock") or 0)), AMBER),
        ("Agotados", sum(1 for p in productos if int(p.get("stock") or 0) <= 0), RED),
    ]
    def grafico_barras(titulo, filas, formato_valor, max_filas=8):
        datos = filas[:max_filas]
        alto_fila = 22
        dibujo = Drawing(ancho_util * 0.96, 28 + alto_fila * max(1, len(datos)))
        dibujo.add(String(0, dibujo.height - 13, titulo, fontName="Helvetica-Bold", fontSize=9, fillColor=NAVY))
        maximo = max([abs(float(v)) for _, v, _ in datos] or [1]) or 1
        for indice, (etiqueta, valor, color_barra) in enumerate(datos):
            y = dibujo.height - 28 - (indice + 1) * alto_fila
            dibujo.add(String(0, y + 5, str(etiqueta)[:27], fontName="Helvetica", fontSize=7.5, fillColor=INK))
            x_barra = 145
            ancho_max = dibujo.width - 225
            dibujo.add(Rect(x_barra, y + 2, ancho_max, 11, fillColor=PALE, strokeColor=LINE, strokeWidth=0.3))
            dibujo.add(Rect(x_barra, y + 2, max(1, ancho_max * abs(float(valor)) / maximo), 11, fillColor=color_barra, strokeColor=color_barra, strokeWidth=0))
            dibujo.add(String(dibujo.width - 72, y + 4, formato_valor(valor), fontName="Helvetica-Bold", fontSize=7.5, fillColor=INK))
        return dibujo
    elementos.append(grafico_barras("Estado de los productos", estados_stock, lambda v: f"{int(v):,} productos", 3))
    categorias_grafico = [(c["categoria"], c["ganancia"], GREEN if c["ganancia"] >= 0 else RED) for c in metricas.get("categorias_rentabilidad", [])]
    if categorias_grafico:
        elementos.append(Spacer(1, 8))
        elementos.append(grafico_barras("Ganancia potencial por categoría · Top 8", categorias_grafico, moneda, 8))
    elementos.append(Spacer(1, 12))

    # TOP 10: página independiente para evitar que la tabla quede cortada
    elementos.append(PageBreak())
    elementos += [Paragraph("Rentabilidad del inventario", estilos["TCoverTitle"]),
                  Paragraph("Productos ordenados por su contribución potencial según el stock actual.", estilos["TSubtitle"]),
                  Spacer(1, 13), Paragraph("Productos con mayor ganancia potencial", estilos["TSection"])]
    elementos.append(Paragraph(
        "Clasificación calculada como (precio de venta − precio de compra) × existencias.",
        estilos["TBodySmall"]
    ))
    elementos.append(Spacer(1, 7))
    rentabilidad = [["CÓDIGO", "PRODUCTO", "EXISTENCIAS", "GANANCIA POTENCIAL"]]
    for item in metricas["productos_mas_rentables"]:
        rentabilidad.append([
            celda(item["codigo"]), celda(item["nombre"]),
            str(item["stock"]), moneda(item["ganancia"])
        ])
    if len(rentabilidad) == 1:
        rentabilidad.append(["—", "No hay datos para mostrar", "—", "—"])
    tabla_top = Table(rentabilidad, repeatRows=1,
                      colWidths=[ancho_util*.17, ancho_util*.43, ancho_util*.16, ancho_util*.24])
    tabla_top.setStyle(tabla_estilo(padding=5))
    tabla_top.setStyle(TableStyle([
        ("ALIGN", (2, 1), (-1, -1), "RIGHT"),
        ("TEXTCOLOR", (3, 1), (3, -1), GREEN),
    ]))
    elementos.append(tabla_top)

    # RENTABILIDAD POR CATEGORÍA
    elementos.append(PageBreak())
    elementos += [Paragraph("Análisis por categoría", estilos["TCoverTitle"]),
                  Paragraph("Valoración y ganancia potencial agrupadas por categoría.", estilos["TSubtitle"]),
                  Spacer(1, 12)]
    categorias = [["CATEGORÍA", "PRODUCTOS", "UNIDADES", "VALOR COMPRA", "VENTA POTENCIAL", "GANANCIA", "MARGEN"]]
    for item in metricas.get("categorias_rentabilidad", []):
        categorias.append([celda(item["categoria"]), str(item["productos"]), f'{item["unidades"]:,}',
                           moneda(item["valor_compra"]), moneda(item["valor_venta"]),
                           moneda(item["ganancia"]), f'{item["margen"]:.2f}%'])
    if len(categorias) == 1:
        categorias.append(["—", "0", "0", "—", "—", "—", "—"])
    tabla_categorias = Table(categorias, repeatRows=1,
        colWidths=[ancho_util*.22, ancho_util*.10, ancho_util*.10, ancho_util*.15,
                   ancho_util*.16, ancho_util*.15, ancho_util*.12])
    tabla_categorias.setStyle(tabla_estilo(padding=5))
    tabla_categorias.setStyle(TableStyle([("ALIGN", (1, 1), (-1, -1), "RIGHT"),
                                          ("TEXTCOLOR", (5, 1), (5, -1), GREEN)]))
    elementos.append(tabla_categorias)

    elementos.append(Spacer(1, 18))
    elementos.append(Paragraph("Productos con margen negativo", estilos["TSection"]))
    elementos.append(Paragraph("Productos cuyo precio de venta unitario es inferior a su costo de compra.", estilos["TBodySmall"]))
    elementos.append(Spacer(1, 7))
    negativos = [["CÓDIGO", "PRODUCTO", "CATEGORÍA", "COSTO", "VENTA", "PÉRDIDA / UNIDAD", "MARGEN"]]
    for item in metricas.get("productos_margen_negativo", []):
        negativos.append([celda(item["codigo"]), celda(item["nombre"]), celda(item["categoria"]),
                          moneda(item["precio_compra"]), moneda(item["precio_venta"]),
                          moneda(item["ganancia_unitaria"]), f'{item["margen"]:.2f}%'])
    if len(negativos) == 1:
        negativos.append(["—", "No se detectaron productos con margen negativo", "—", "—", "—", "—", "—"])
    tabla_negativos = Table(negativos, repeatRows=1,
        colWidths=[ancho_util*.12, ancho_util*.22, ancho_util*.16, ancho_util*.12,
                   ancho_util*.12, ancho_util*.16, ancho_util*.10])
    tabla_negativos.setStyle(tabla_estilo(padding=4))
    tabla_negativos.setStyle(TableStyle([("ALIGN", (3, 1), (-1, -1), "RIGHT"),
                                         ("TEXTCOLOR", (3, 1), (5, -1), RED),
                                         ("BACKGROUND", (0, 1), (-1, -1), RED_LIGHT),
                                         ("FONTNAME", (5, 1), (5, -1), "Helvetica-Bold")]))
    elementos.append(tabla_negativos)

    # ALERTAS DE STOCK
    elementos.append(PageBreak())
    elementos += [Paragraph("Alertas de inventario", estilos["TCoverTitle"]),
                  Paragraph("Productos cuyo stock actual es igual o inferior al mínimo configurado.", estilos["TSubtitle"]),
                  Spacer(1, 13)]
    alerta_intro = Table([[
        Paragraph(f'<font color="#D97706"><b>{len(metricas["bajo_stock"]):,} productos requieren atención</b></font>', estilos["TBodySmall"]),
        Paragraph("Revisa estas existencias y planifica la reposición según tu operación.", estilos["TBodySmall"])
    ]], colWidths=[ancho_util*.34, ancho_util*.66])
    alerta_intro.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), AMBER_LIGHT),
        ("BOX", (0, 0), (-1, -1), 0.6, colors.HexColor("#FDE68A")),
        ("LEFTPADDING", (0, 0), (-1, -1), 9),
        ("RIGHTPADDING", (0, 0), (-1, -1), 9),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
    ]))
    elementos += [alerta_intro, Spacer(1, 10)]
    bajo = [["CÓDIGO", "PRODUCTO", "CATEGORÍA", "STOCK ACTUAL", "STOCK MÍNIMO", "DIFERENCIA"]]
    for item in sorted(metricas["bajo_stock"], key=lambda x: int(x.get("stock") or 0)):
        stock = int(item.get("stock") or 0)
        minimo = int(item.get("min_stock") or 0)
        bajo.append([
            celda(item["codigo"]), celda(item["nombre"]), celda(item.get("categoria", "—")),
            str(stock), str(minimo), str(minimo - stock)
        ])
    if len(bajo) == 1:
        bajo.append(["—", "No hay productos con bajo stock", "—", "—", "—", "—"])
    tabla_bajo = Table(bajo, repeatRows=1,
                       colWidths=[ancho_util*.14, ancho_util*.32, ancho_util*.20,
                                  ancho_util*.12, ancho_util*.12, ancho_util*.10])
    tabla_bajo.setStyle(tabla_estilo(padding=4))
    tabla_bajo.setStyle(TableStyle([
        ("ALIGN", (3, 1), (-1, -1), "CENTER"),
        ("TEXTCOLOR", (5, 1), (5, -1), RED),
    ]))
    elementos.append(tabla_bajo)

    # RESUMEN DE ALERTAS INTELIGENTES (SQLite)
    elementos.append(Spacer(1, 16))
    elementos.append(Paragraph("Resumen de alertas inteligentes", estilos["TSection"]))
    elementos.append(Paragraph("Trazabilidad de incidencias registradas localmente en SQLite al momento de generar este PDF.", estilos["TBodySmall"]))
    elementos.append(Spacer(1, 7))
    kpi_alertas = [[Paragraph(f"<b>Activas: {resumen_alertas.get('activas', 0)}</b>", estilos["TBodySmall"]), Paragraph(f"<b>Críticas: {resumen_alertas.get('criticas', 0)}</b>", estilos["TBodySmall"]), Paragraph(f"<b>Atendidas: {resumen_alertas.get('atendidas', 0)}</b>", estilos["TBodySmall"]), Paragraph(f"<b>Resueltas: {resumen_alertas.get('resueltas', 0)}</b>", estilos["TBodySmall"])]]
    tabla_kpi_alertas = Table(kpi_alertas, colWidths=[ancho_util / 4] * 4)
    tabla_kpi_alertas.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), BLUE_LIGHT), ("BOX", (0, 0), (-1, -1), 0.5, LINE), ("TOPPADDING", (0, 0), (-1, -1), 9), ("BOTTOMPADDING", (0, 0), (-1, -1), 9), ("ALIGN", (0, 0), (-1, -1), "CENTER")]))
    elementos.append(tabla_kpi_alertas)
    elementos.append(Spacer(1, 8))
    alertas_tabla = [["CÓDIGO", "PRODUCTO", "INCIDENCIA", "PRIORIDAD", "ESTADO", "DETECTADA", "OBSERVACIÓN"]]
    for alerta in alertas_reales:
        if alerta.get("estado") not in ("Activa", "Atendida"):
            continue
        tipo_alerta = {"agotado": "Producto agotado", "stock_bajo": "Stock bajo", "margen_negativo": "Margen negativo"}.get(alerta.get("tipo"), alerta.get("tipo", ""))
        fecha = str(alerta.get("creada_en", "")).replace("T", " ")[:16]
        observacion = escape(str(alerta.get("observaciones") or alerta.get("mensaje") or ""))
        alertas_tabla.append([celda(escape(str(alerta.get("codigo", "")))), celda(escape(str(alerta.get("producto", "")))), celda(tipo_alerta), str(alerta.get("prioridad", "")), str(alerta.get("estado", "")), fecha, celda(observacion)])
    if len(alertas_tabla) == 1:
        alertas_tabla.append(["—", "No hay alertas activas o atendidas", "—", "—", "—", "—", "—"])
    tabla_alertas = Table(alertas_tabla, repeatRows=1, colWidths=[ancho_util*.10, ancho_util*.18, ancho_util*.15, ancho_util*.10, ancho_util*.10, ancho_util*.14, ancho_util*.23])
    tabla_alertas.setStyle(tabla_estilo(padding=4))
    for idx, fila_alerta in enumerate(alertas_tabla[1:], start=1):
        estado_alerta = fila_alerta[4]
        color_estado = RED if fila_alerta[3] == "Crítica" else (GREEN if estado_alerta == "Atendida" else AMBER)
        tabla_alertas.setStyle(TableStyle([("TEXTCOLOR", (3, idx), (4, idx), color_estado), ("FONTNAME", (3, idx), (4, idx), "Helvetica-Bold")]))
    elementos.append(tabla_alertas)
    elementos.append(Spacer(1, 8))
    texto_hallazgos = (f"Hallazgos automáticos: <b>{len(metricas.get('bajo_stock', []))}</b> productos están en nivel de stock bajo o agotado; <b>{metricas.get('cantidad_margen_negativo', 0)}</b> productos tienen precio de venta inferior al costo; y hay <b>{resumen_alertas.get('activas', 0)}</b> alertas activas que requieren seguimiento.")
    hallazgos = Table([[Paragraph(texto_hallazgos, estilos["TBodySmall"])]], colWidths=[ancho_util])
    hallazgos.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), PALE), ("BOX", (0, 0), (-1, -1), 0.5, LINE), ("LEFTPADDING", (0, 0), (-1, -1), 9), ("RIGHTPADDING", (0, 0), (-1, -1), 9), ("TOPPADDING", (0, 0), (-1, -1), 8), ("BOTTOMPADDING", (0, 0), (-1, -1), 8)]))
    elementos.append(hallazgos)

    # INVENTARIO COMPLETO
    elementos.append(PageBreak())
    elementos += [Paragraph("Detalle completo del inventario", estilos["TCoverTitle"]),
                  Paragraph(f"{len(productos):,} productos incluidos en el archivo analizado.", estilos["TSubtitle"]),
                  Spacer(1, 12)]
    detalle = [["CÓDIGO", "PRODUCTO", "CATEGORÍA", "COMPRA", "VENTA", "STOCK", "MÍNIMO", "ESTADO"]]
    for item in productos:
        stock = int(item.get("stock") or 0)
        minimo = int(item.get("min_stock") or 0)
        estado = "Agotado" if stock <= 0 else ("Stock bajo" if stock <= minimo else "Disponible")
        detalle.append([
            celda(item["codigo"]), celda(item["nombre"]), celda(item.get("categoria", "—")),
            moneda(item.get("precio_compra", 0)), moneda(item.get("precio_venta", 0)),
            f"{stock:,}", f"{minimo:,}", estado
        ])
    tabla_detalle = Table(
        detalle, repeatRows=1, splitByRow=1,
        colWidths=[ancho_util*.11, ancho_util*.25, ancho_util*.16,
                   ancho_util*.105, ancho_util*.105, ancho_util*.08,
                   ancho_util*.08, ancho_util*.115]
    )
    tabla_detalle.setStyle(tabla_estilo(padding=2))
    tabla_detalle.setStyle(TableStyle([
        ("ALIGN", (3, 1), (-2, -1), "RIGHT"),
        ("FONTSIZE", (0, 1), (-1, -1), 6.3),
        ("LEADING", (0, 1), (-1, -1), 7.2),
        ("VALIGN", (0, 1), (-1, -1), "MIDDLE"),
    ]))
    # Colorear estados de forma legible sin perder el patrón de filas.
    for idx, row in enumerate(detalle[1:], start=1):
        estado = row[-1]
        if estado == "Agotado":
            tabla_detalle.setStyle(TableStyle([("TEXTCOLOR", (7, idx), (7, idx), RED),
                                               ("FONTNAME", (7, idx), (7, idx), "Helvetica-Bold")]))
        elif estado == "Stock bajo":
            tabla_detalle.setStyle(TableStyle([("TEXTCOLOR", (7, idx), (7, idx), AMBER),
                                               ("FONTNAME", (7, idx), (7, idx), "Helvetica-Bold")]))
        else:
            tabla_detalle.setStyle(TableStyle([("TEXTCOLOR", (7, idx), (7, idx), GREEN)]))
    elementos.append(tabla_detalle)

    documento.build(elementos, onFirstPage=dibujar_marco, onLaterPages=dibujar_marco)
    return archivo_pdf


def main():
    print("\n=== TERMICOUD AUTOREPORT ===")

    productos = cargar_inventario()
    metricas = calcular_metricas(productos)

    archivo = generar_pdf(productos, metricas)

    print(f"\nProductos procesados: {metricas['total_productos']}")
    print(f"Unidades disponibles: {metricas['unidades']}")
    print(f"Productos con bajo stock: {len(metricas['bajo_stock'])}")
    print(f"Valor de compra: ${metricas['valor_compra']:,.2f}")
    print(f"\nPDF generado correctamente:\n{archivo}")


if __name__ == "__main__":
    main()
