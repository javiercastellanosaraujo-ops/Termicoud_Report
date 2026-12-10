"""Exportación Excel/PDF y respaldo consistente de la base SQLite."""
import sqlite3
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle

from movimientos import DB_PATH


def validar_fechas(fecha_desde=None, fecha_hasta=None):
    """Valida formato AAAA-MM-DD y orden del rango."""
    desde = datetime.strptime(fecha_desde, "%Y-%m-%d").date() if fecha_desde else None
    hasta = datetime.strptime(fecha_hasta, "%Y-%m-%d").date() if fecha_hasta else None
    if desde and hasta and desde > hasta:
        raise ValueError("La fecha inicial no puede ser posterior a la fecha final.")
    return desde, hasta


def exportar_movimientos_excel(registros, destino):
    wb = Workbook()
    resumen = wb.active
    resumen.title = "Resumen"
    entradas = sum(int(r["cantidad"]) for r in registros if r["tipo"] == "Entrada")
    salidas = sum(int(r["cantidad"]) for r in registros if r["tipo"] == "Salida")
    filas = [
        ["REPORTE DE MOVIMIENTOS · TERMICOUD AUTOREPORT"],
        ["Generado", datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
        ["Movimientos incluidos", len(registros)],
        ["Unidades ingresadas", entradas],
        ["Unidades retiradas", salidas],
        ["Balance neto", entradas - salidas],
    ]
    for fila in filas:
        resumen.append(fila)
    resumen.merge_cells("A1:B1")
    resumen["A1"].font = Font(size=15, bold=True, color="FFFFFF")
    resumen["A1"].fill = PatternFill("solid", fgColor="17243A")
    for n in range(2, 7):
        resumen.cell(n, 1).font = Font(bold=True, color="24334D")
    resumen.column_dimensions["A"].width = 34
    resumen.column_dimensions["B"].width = 28

    detalle = wb.create_sheet("Movimientos")
    detalle.append(["Fecha y hora", "Código", "Producto", "Tipo", "Cantidad", "Motivo / referencia"])
    for r in registros:
        detalle.append([r.get("fecha"), r.get("codigo"), r.get("producto"),
                        r.get("tipo"), int(r.get("cantidad") or 0), r.get("motivo")])
    for cell in detalle[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="2563EB")
        cell.alignment = Alignment(horizontal="center")
    for i, width in enumerate([21, 16, 30, 14, 12, 42], 1):
        detalle.column_dimensions[get_column_letter(i)].width = width
    detalle.freeze_panes = "A2"
    detalle.auto_filter.ref = detalle.dimensions
    for row in detalle.iter_rows(min_row=2):
        row[3].font = Font(bold=True, color="15966A" if row[3].value == "Entrada" else "DC4C4C")
    destino = Path(destino)
    destino.parent.mkdir(parents=True, exist_ok=True)
    wb.save(destino)
    return destino


def exportar_movimientos_pdf(registros, destino):
    destino = Path(destino)
    destino.parent.mkdir(parents=True, exist_ok=True)
    entradas = sum(int(r["cantidad"]) for r in registros if r["tipo"] == "Entrada")
    salidas = sum(int(r["cantidad"]) for r in registros if r["tipo"] == "Salida")
    styles = getSampleStyleSheet()
    title = ParagraphStyle("MovementTitle", parent=styles["Title"],
                           textColor=colors.HexColor("#17243A"), fontSize=17)
    story = [
        Paragraph("TERMICOUD AUTOREPORT", title),
        Paragraph("Reporte de movimientos de inventario", styles["Heading2"]),
        Paragraph(f"Generado: {datetime.now():%Y-%m-%d %H:%M:%S} · Registros: {len(registros)}", styles["Normal"]),
        Spacer(1, 5 * mm),
    ]
    summary = [
        ["Unidades ingresadas", "Unidades retiradas", "Balance neto", "Movimientos"],
        [f"{entradas:,}", f"{salidas:,}", f"{entradas-salidas:+,}", f"{len(registros):,}"],
    ]
    kpi = Table(summary, colWidths=[60 * mm] * 4)
    kpi.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#E9EFF8")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.HexColor("#24334D")),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTNAME", (0, 1), (-1, 1), "Helvetica-Bold"),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("GRID", (0, 0), (-1, -1), .4, colors.HexColor("#DCE5F2")),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
    ]))
    story += [kpi, Spacer(1, 6 * mm)]
    data = [["FECHA", "CÓDIGO", "PRODUCTO", "TIPO", "CANTIDAD", "MOTIVO / REFERENCIA"]]
    for r in registros:
        data.append([str(r.get("fecha", "")), str(r.get("codigo", "")),
                     str(r.get("producto", "")), str(r.get("tipo", "")),
                     str(r.get("cantidad", "")), str(r.get("motivo", ""))])
    table = Table(data, repeatRows=1,
                  colWidths=[34 * mm, 24 * mm, 42 * mm, 20 * mm, 20 * mm, 99 * mm])
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2563EB")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 7),
        ("GRID", (0, 0), (-1, -1), .35, colors.HexColor("#DCE5F2")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F4F7FC")]),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
    ]))
    story.append(table)
    doc = SimpleDocTemplate(str(destino), pagesize=landscape(A4),
                            rightMargin=10 * mm, leftMargin=10 * mm,
                            topMargin=12 * mm, bottomMargin=12 * mm)
    doc.build(story)
    return destino


def crear_respaldo_movimientos(destino, origen_db=None):
    """Copia SQLite de forma consistente y cierra siempre ambas conexiones."""
    origen_db = Path(origen_db or DB_PATH)
    destino = Path(destino)

    if not origen_db.exists():
        raise FileNotFoundError(f"No existe la base de datos: {origen_db}")
    if origen_db.resolve() == destino.resolve():
        raise ValueError("El respaldo debe guardarse en un archivo distinto a la base original.")

    destino.parent.mkdir(parents=True, exist_ok=True)
    origen = sqlite3.connect(origen_db)
    copia = sqlite3.connect(destino)
    try:
        origen.backup(copia)
        copia.commit()
    finally:
        copia.close()
        origen.close()

    return destino
