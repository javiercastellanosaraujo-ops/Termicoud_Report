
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

BASE_DIR = Path(__file__).resolve().parent.parent
EXCEL_FILE = BASE_DIR / "data" / "inventario.xlsx"
REPORTS_DIR = BASE_DIR / "reports"


def cargar_inventario():
    if not EXCEL_FILE.exists():
        raise FileNotFoundError(
            f"No se encontró el archivo: {EXCEL_FILE}"
        )

    libro = load_workbook(EXCEL_FILE, data_only=True)
    hoja = libro.active

    encabezados = [
        celda.value for celda in hoja[1]
    ]

    productos = []

    for fila in hoja.iter_rows(min_row=2, values_only=True):
        registro = dict(zip(encabezados, fila))

        if not registro.get("codigo"):
            continue

        productos.append(registro)

    libro.close()
    return productos


def calcular_metricas(productos):
    total_productos = len(productos)

    unidades = sum(
        int(p["stock"] or 0)
        for p in productos
    )

    valor_compra = sum(
        float(p["precio_compra"] or 0) * int(p["stock"] or 0)
        for p in productos
    )

    valor_venta = sum(
        float(p["precio_venta"] or 0) * int(p["stock"] or 0)
        for p in productos
    )

    ganancia_potencial = valor_venta - valor_compra

    margen_ganancia = (
        (ganancia_potencial / valor_venta) * 100
        if valor_venta > 0 else 0
    )

    bajo_stock = [
        p for p in productos
        if int(p["stock"] or 0) <= int(p["min_stock"] or 0)
    ]

    rentabilidad_productos = []

    for p in productos:
        stock = int(p["stock"] or 0)
        compra = float(p["precio_compra"] or 0)
        venta = float(p["precio_venta"] or 0)

        ganancia = (venta - compra) * stock

        rentabilidad_productos.append({
            "codigo": p["codigo"],
            "nombre": p["nombre"],
            "stock": stock,
            "ganancia": ganancia
        })

    productos_mas_rentables = sorted(
        rentabilidad_productos,
        key=lambda p: p["ganancia"],
        reverse=True
    )[:10]

    return {
        "total_productos": total_productos,
        "unidades": unidades,
        "valor_compra": valor_compra,
        "valor_venta": valor_venta,
        "ganancia_potencial": ganancia_potencial,
        "margen_ganancia": margen_ganancia,
        "bajo_stock": bajo_stock,
        "productos_mas_rentables": productos_mas_rentables
    }



def generar_pdf(productos, metricas):
    REPORTS_DIR.mkdir(exist_ok=True)

    fecha = datetime.now().strftime("%Y%m%d_%H%M%S")
    archivo_pdf = REPORTS_DIR / f"reporte_inventario_{fecha}.pdf"

    documento = SimpleDocTemplate(
        str(archivo_pdf),
        pagesize=landscape(A4),
        rightMargin=30,
        leftMargin=30,
        topMargin=35,
        bottomMargin=30
    )

    estilos = getSampleStyleSheet()

    titulo = ParagraphStyle(
        "TituloTermicoud",
        parent=estilos["Title"],
        textColor=colors.HexColor("#172554"),
        alignment=TA_CENTER,
        fontSize=20,
        spaceAfter=8
    )

    elementos = []

    elementos.append(
        Paragraph("TERMICLOUD AUTOREPORT", titulo)
    )

    elementos.append(
        Paragraph(
            f"Reporte de inventario | "
            f"Generado: {datetime.now().strftime('%d/%m/%Y %H:%M')}",
            estilos["Normal"]
        )
    )

    elementos.append(Spacer(1, 20))

    
    resumen = [
        ["INDICADOR", "RESULTADO"],
        ["Productos registrados", str(metricas["total_productos"])],
        ["Unidades disponibles", f'{metricas["unidades"]:,}'],
        ["Valor total de compra", f'${metricas["valor_compra"]:,.2f}'],
        ["Valor potencial de venta", f'${metricas["valor_venta"]:,.2f}'],
        ["Ganancia potencial", f'${metricas["ganancia_potencial"]:,.2f}'],
        ["Margen de ganancia", f'{metricas["margen_ganancia"]:.2f}%'],
        ["Productos con bajo stock", str(len(metricas["bajo_stock"]))]
    ]

    tabla_resumen = Table(
        resumen,
        colWidths=[260, 220]
    )

    tabla_resumen.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#172554")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("BACKGROUND", (0, 1), (-1, -1), colors.HexColor("#EFF6FF")),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
        ("PADDING", (0, 0), (-1, -1), 8)
    ]))

    elementos.append(Paragraph("Resumen general", estilos["Heading2"]))
    elementos.append(tabla_resumen)
    elementos.append(Spacer(1, 22))


# ---------------- TOP 10 PRODUCTOS RENTABLES ----------------

    elementos.append(PageBreak())

    elementos.append(
        Paragraph(
            "Top 10 productos más rentables",
            estilos["Heading2"]
        )
    )

    elementos.append(
        Paragraph(
            "Productos ordenados según su ganancia potencial "
            "considerando las existencias actuales.",
            estilos["Normal"]
        )
    )

    elementos.append(Spacer(1, 10))

    datos_rentabilidad = [[
        "Código",
        "Producto",
        "Existencias",
        "Ganancia potencial"
    ]]

    for p in metricas["productos_mas_rentables"]:
        datos_rentabilidad.append([
            str(p["codigo"]),
            str(p["nombre"]),
            str(p["stock"]),
            f'${p["ganancia"]:,.2f}'
        ])

    tabla_rentabilidad = Table(
        datos_rentabilidad,
        repeatRows=1,
        colWidths=[110, 280, 120, 160]
    )

    tabla_rentabilidad.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#172554")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E1")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [
            colors.white,
            colors.HexColor("#F1F5F9")
        ]),
        ("ALIGN", (2, 1), (2, -1), "CENTER"),
        ("ALIGN", (3, 1), (3, -1), "RIGHT"),
        ("PADDING", (0, 0), (-1, -1), 8)
    ]))

    elementos.append(tabla_rentabilidad)
    elementos.append(Spacer(1, 22))


    elementos.append(
        Paragraph("Productos que requieren reposición", estilos["Heading2"])
    )

    datos_bajo_stock = [
        ["Código", "Producto", "Categoría", "Stock", "Mínimo"]
    ]

    for p in metricas["bajo_stock"]:
        datos_bajo_stock.append([
            str(p["codigo"]),
            str(p["nombre"]),
            str(p["categoria"]),
            str(p["stock"]),
            str(p["min_stock"])
        ])

    if len(datos_bajo_stock) == 1:
        datos_bajo_stock.append([
            "-", "No hay productos con bajo stock", "-", "-", "-"
        ])

    tabla_stock = Table(
        datos_bajo_stock,
        repeatRows=1,
        colWidths=[95, 220, 150, 75, 75]
    )

    tabla_stock.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#172554")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E1")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [
            colors.white, colors.HexColor("#F1F5F9")
        ]),
        ("PADDING", (0, 0), (-1, -1), 6)
    ]))

    elementos.append(tabla_stock)
    elementos.append(Spacer(1, 22))

    elementos.append(
        Paragraph("Detalle completo del inventario", estilos["Heading2"])
    )

    detalle = [[
        "Código", "Producto", "Categoría",
        "Compra", "Venta", "Stock", "Mínimo"
    ]]

    for p in productos:
        detalle.append([
            str(p["codigo"]),
            str(p["nombre"]),
            str(p["categoria"]),
            f'${float(p["precio_compra"]):.2f}',
            f'${float(p["precio_venta"]):.2f}',
            str(p["stock"]),
            str(p["min_stock"])
        ])

    tabla_detalle = Table(
        detalle,
        repeatRows=1,
        colWidths=[85, 160, 105, 75, 75, 55, 55]
    )

    tabla_detalle.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#172554")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 7),
        ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#CBD5E1")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [
            colors.white, colors.HexColor("#F1F5F9")
        ]),
        ("PADDING", (0, 0), (-1, -1), 5)
    ]))

    elementos.append(tabla_detalle)

    documento.build(elementos)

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
