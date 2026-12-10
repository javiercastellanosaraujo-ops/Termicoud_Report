"""Análisis de rentabilidad comercial y utilidad estimada después de gastos.

Los importes sobre existencias son potenciales: no representan ventas realizadas.
"""
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer


def _numero(valor, campo):
    try:
        numero = float(valor or 0)
    except (TypeError, ValueError):
        raise ValueError(f"El campo {campo} debe ser numérico.")
    if numero < 0:
        raise ValueError(f"El campo {campo} no puede ser negativo.")
    return numero


def analizar_rentabilidad(productos, margen_objetivo=30.0, busqueda="", categoria=None,
                          gasto_adicional_unitario=0.0, comision_venta_pct=0.0):
    """Calcula rentabilidad comercial y utilidad estimada neta de gastos configurados.

    gasto_adicional_unitario: gastos adicionales por unidad (transporte, empaque, etc.).
    comision_venta_pct: comisión aplicada sobre el precio de venta.
    """
    objetivo = _numero(margen_objetivo, "El margen objetivo")
    gasto_extra = _numero(gasto_adicional_unitario, "Los gastos adicionales por unidad")
    comision = _numero(comision_venta_pct, "La comisión de venta")
    if objetivo >= 100:
        raise ValueError("El margen objetivo debe ser menor que 100%.")
    if comision >= 100 or (objetivo + comision) >= 100:
        raise ValueError("El margen objetivo más la comisión debe ser menor que 100%.")
    consulta = str(busqueda or "").strip().casefold()
    categoria_filtro = str(categoria or "").strip()
    filas = []
    for p in productos:
        codigo = str(p.get("codigo") or "").strip()
        nombre = str(p.get("nombre") or codigo)
        cat = str(p.get("categoria") or "Sin categoría")
        if consulta and consulta not in f"{codigo} {nombre} {cat}".casefold():
            continue
        if categoria_filtro and categoria_filtro != "Todas" and cat != categoria_filtro:
            continue
        costo = _numero(p.get("precio_compra"), "Precio de compra")
        precio = _numero(p.get("precio_venta"), "Precio de venta")
        stock = int(_numero(p.get("stock"), "Stock"))
        ganancia_unitaria = precio - costo
        margen = ganancia_unitaria / precio * 100 if precio > 0 else 0.0
        markup = ganancia_unitaria / costo * 100 if costo > 0 else 0.0
        comision_unidad = precio * comision / 100
        utilidad_neta_unidad = ganancia_unitaria - gasto_extra - comision_unidad
        margen_neto = utilidad_neta_unidad / precio * 100 if precio > 0 else 0.0
        costo_stock = costo * stock
        venta_stock = precio * stock
        ganancia_stock = ganancia_unitaria * stock
        gastos_extra_stock = gasto_extra * stock
        comisiones_stock = comision_unidad * stock
        utilidad_neta_stock = utilidad_neta_unidad * stock
        precio_sugerido = (costo + gasto_extra) / (1 - (objetivo + comision) / 100)
        estado = ("Pérdida" if utilidad_neta_unidad < 0 else
                  "Sin precio" if precio <= 0 else
                  "Bajo objetivo" if margen_neto < objetivo else "Rentable")
        filas.append({
            "codigo": codigo, "nombre": nombre, "categoria": cat, "stock": stock,
            "costo_unitario": costo, "precio_venta": precio,
            "ganancia_unitaria": ganancia_unitaria, "margen": margen, "markup": markup,
            "gasto_adicional_unitario": gasto_extra, "comision_unitaria": comision_unidad,
            "utilidad_neta_unitaria": utilidad_neta_unidad, "margen_neto": margen_neto,
            "valor_compra": costo_stock, "valor_venta": venta_stock,
            "ganancia_potencial": ganancia_stock, "gastos_adicionales_potenciales": gastos_extra_stock,
            "comisiones_potenciales": comisiones_stock, "utilidad_neta_potencial": utilidad_neta_stock,
            "margen_objetivo": objetivo, "precio_sugerido": precio_sugerido,
            "ajuste_precio": precio_sugerido - precio, "estado": estado,
            "estado_stock": "Sin stock" if stock <= 0 else "Con existencias",
        })
    categorias = {}
    for p in filas:
        c = categorias.setdefault(p["categoria"], {
            "categoria": p["categoria"], "productos": 0, "unidades": 0,
            "valor_compra": 0.0, "valor_venta": 0.0, "ganancia_potencial": 0.0,
            "utilidad_neta_potencial": 0.0,
        })
        c["productos"] += 1
        c["unidades"] += p["stock"]
        for key in ("valor_compra", "valor_venta", "ganancia_potencial", "utilidad_neta_potencial"):
            c[key] += p[key]
    for c in categorias.values():
        c["margen"] = c["ganancia_potencial"] / c["valor_venta"] * 100 if c["valor_venta"] else 0.0
        c["margen_neto"] = c["utilidad_neta_potencial"] / c["valor_venta"] * 100 if c["valor_venta"] else 0.0
        c["markup"] = c["ganancia_potencial"] / c["valor_compra"] * 100 if c["valor_compra"] else 0.0
    filas.sort(key=lambda x: (x["utilidad_neta_potencial"], x["margen_neto"], x["nombre"].casefold()), reverse=True)
    categorias_ordenadas = sorted(categorias.values(), key=lambda x: x["utilidad_neta_potencial"], reverse=True)
    total_costo = sum(p["valor_compra"] for p in filas)
    total_venta = sum(p["valor_venta"] for p in filas)
    total_ganancia = sum(p["ganancia_potencial"] for p in filas)
    total_gastos = sum(p["gastos_adicionales_potenciales"] for p in filas)
    total_comisiones = sum(p["comisiones_potenciales"] for p in filas)
    utilidad_neta = sum(p["utilidad_neta_potencial"] for p in filas)
    return {
        "productos": filas, "categorias": categorias_ordenadas,
        "total_productos": len(filas), "unidades": sum(p["stock"] for p in filas),
        "valor_compra": total_costo, "valor_venta": total_venta,
        "ganancia_potencial": total_ganancia,
        "gasto_adicional_unitario": gasto_extra, "comision_venta_pct": comision,
        "gastos_adicionales_potenciales": total_gastos,
        "comisiones_potenciales": total_comisiones,
        "utilidad_neta_potencial": utilidad_neta,
        "margen_global": total_ganancia / total_venta * 100 if total_venta else 0.0,
        "margen_neto_global": utilidad_neta / total_venta * 100 if total_venta else 0.0,
        "markup_global": total_ganancia / total_costo * 100 if total_costo else 0.0,
        "margen_objetivo": objetivo,
        "productos_en_perdida": [p for p in filas if p["estado"] == "Pérdida"],
        "productos_bajo_objetivo": [p for p in filas if p["estado"] in ("Pérdida", "Bajo objetivo", "Sin precio")],
        "productos_sin_stock": [p for p in filas if p["stock"] <= 0],
        "top_rentables": sorted(filas, key=lambda x: x["utilidad_neta_potencial"], reverse=True)[:10],
        "menor_rentabilidad": sorted(filas, key=lambda x: x["utilidad_neta_potencial"])[:10],
        "categorias_disponibles": sorted({p["categoria"] for p in filas}, key=str.casefold),
    }


def exportar_excel(analisis, destino):
    destino = Path(destino)
    destino.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    resumen = wb.active
    resumen.title = "Resumen"
    resumen.append(["Indicador", "Resultado"])
    for fila in [
        ("Productos analizados", analisis["total_productos"]),
        ("Unidades", analisis["unidades"]),
        ("Valor de compra potencial", analisis["valor_compra"]),
        ("Venta potencial", analisis["valor_venta"]),
        ("Ganancia comercial potencial", analisis["ganancia_potencial"]),
        ("Gastos adicionales potenciales", analisis["gastos_adicionales_potenciales"]),
        ("Comisiones potenciales", analisis["comisiones_potenciales"]),
        ("Utilidad neta estimada", analisis["utilidad_neta_potencial"]),
        ("Margen comercial (%)", analisis["margen_global"]),
        ("Margen neto estimado (%)", analisis["margen_neto_global"]),
        ("Markup global (%)", analisis["markup_global"]),
        ("Margen objetivo (%)", analisis["margen_objetivo"]),
        ("Gasto adicional por unidad", analisis["gasto_adicional_unitario"]),
        ("Comisión de venta (%)", analisis["comision_venta_pct"]),
        ("Productos con pérdida", len(analisis["productos_en_perdida"])),
        ("Productos sin stock", len(analisis["productos_sin_stock"])),
    ]:
        resumen.append(list(fila))
    detalle = wb.create_sheet("Productos")
    detalle.append(["Código", "Producto", "Categoría", "Stock", "Costo unit.", "Precio venta",
                    "Ganancia comercial/unidad", "Margen comercial %", "Gasto extra/unidad",
                    "Comisión/unidad", "Utilidad neta/unidad", "Margen neto %", "Valor compra",
                    "Venta potencial", "Ganancia comercial potencial", "Utilidad neta potencial",
                    "Precio sugerido", "Ajuste sugerido", "Estado rentabilidad", "Estado stock"])
    for p in analisis["productos"]:
        detalle.append([p["codigo"], p["nombre"], p["categoria"], p["stock"], p["costo_unitario"],
                        p["precio_venta"], p["ganancia_unitaria"], p["margen"],
                        p["gasto_adicional_unitario"], p["comision_unitaria"],
                        p["utilidad_neta_unitaria"], p["margen_neto"], p["valor_compra"],
                        p["valor_venta"], p["ganancia_potencial"], p["utilidad_neta_potencial"],
                        p["precio_sugerido"], p["ajuste_precio"], p["estado"], p["estado_stock"]])
    cat = wb.create_sheet("Categorías")
    cat.append(["Categoría", "Productos", "Unidades", "Valor compra", "Venta potencial",
                "Ganancia comercial", "Utilidad neta estimada", "Margen comercial %", "Margen neto %"])
    for p in analisis["categorias"]:
        cat.append([p["categoria"], p["productos"], p["unidades"], p["valor_compra"],
                    p["valor_venta"], p["ganancia_potencial"], p["utilidad_neta_potencial"],
                    p["margen"], p["margen_neto"]])
    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="17243A")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for col in ws.columns:
            letter = col[0].column_letter
            ws.column_dimensions[letter].width = min(34, max(12, max(len(str(x.value or "")) for x in col) + 2))
    wb.save(destino)
    return destino


def exportar_pdf(analisis, destino):
    destino = Path(destino)
    destino.parent.mkdir(parents=True, exist_ok=True)
    doc = SimpleDocTemplate(str(destino), pagesize=landscape(A4), rightMargin=28, leftMargin=28,
                            topMargin=30, bottomMargin=30, title="Análisis de rentabilidad - Termicoud")
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="SmallCell", parent=styles["BodyText"], fontSize=7, leading=8))
    money = lambda x: f"USD {x:,.2f}"
    story = [
        Paragraph("Termicoud AutoReport · Análisis de rentabilidad", styles["Title"]),
        Paragraph(f"Generado: {datetime.now():%d/%m/%Y %H:%M} · Margen objetivo: {analisis['margen_objetivo']:.2f}%", styles["Normal"]),
        Spacer(1, 8),
        Paragraph("Proyección sobre existencias actuales; no representa ventas realizadas. La utilidad neta es estimada según los gastos configurados.", styles["Italic"]),
        Spacer(1, 10),
    ]
    kpis = [
        ["Productos", "Unidades", "Compra", "Venta potencial", "Ganancia comercial", "Gastos extra", "Comisiones", "Utilidad neta"],
        [str(analisis["total_productos"]), str(analisis["unidades"]), money(analisis["valor_compra"]),
         money(analisis["valor_venta"]), money(analisis["ganancia_potencial"]),
         money(analisis["gastos_adicionales_potenciales"]), money(analisis["comisiones_potenciales"]),
         money(analisis["utilidad_neta_potencial"])],
    ]
    table = Table(kpis, repeatRows=1)
    table.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#17243A")),
        ("TEXTCOLOR",(0,0),(-1,0),colors.white),("GRID",(0,0),(-1,-1),.4,colors.HexColor("#DCE4EF")),
        ("FONTSIZE",(0,0),(-1,-1),6.5),("ALIGN",(0,0),(-1,-1),"CENTER"),("PADDING",(0,0),(-1,-1),5)]))
    story += [table, Spacer(1, 8),
              Paragraph(f"Margen comercial: {analisis['margen_global']:.2f}% · Margen neto estimado: {analisis['margen_neto_global']:.2f}% · Gastos extra/unidad: {money(analisis['gasto_adicional_unitario'])} · Comisión: {analisis['comision_venta_pct']:.2f}%", styles["Normal"]),
              Spacer(1, 12), Paragraph("Rentabilidad por categoría", styles["Heading2"])]
    rows = [["Categoría", "Productos", "Unidades", "Compra", "Venta", "Ganancia comercial", "Utilidad neta", "Margen neto"]]
    rows += [[p["categoria"], str(p["productos"]), str(p["unidades"]), money(p["valor_compra"]),
              money(p["valor_venta"]), money(p["ganancia_potencial"]), money(p["utilidad_neta_potencial"]),
              f"{p['margen_neto']:.2f}%"] for p in analisis["categorias"]]
    table = Table(rows, repeatRows=1)
    table.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#2563EB")),
        ("TEXTCOLOR",(0,0),(-1,0),colors.white),("GRID",(0,0),(-1,-1),.35,colors.HexColor("#DCE4EF")),
        ("FONTSIZE",(0,0),(-1,-1),6.5),("PADDING",(0,0),(-1,-1),5)]))
    story += [table, Spacer(1, 12), Paragraph("Productos y escenarios de precio", styles["Heading2"])]
    rows = [["Código", "Producto", "Stock", "Costo", "Precio", "Margen comercial", "Margen neto", "Precio sugerido", "Estado"]]
    rows += [[p["codigo"], Paragraph(str(p["nombre"]), styles["SmallCell"]), str(p["stock"]),
              money(p["costo_unitario"]), money(p["precio_venta"]), f'{p["margen"]:.1f}%',
              f'{p["margen_neto"]:.1f}%', money(p["precio_sugerido"]),
              "Sin stock" if p["stock"] <= 0 else p["estado"]] for p in analisis["productos"]]
    if len(rows) == 1:
        rows.append(["—", "Sin productos", "—", "—", "—", "—", "—", "—", "—"])
    table = Table(rows, repeatRows=1)
    table.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#17243A")),
        ("TEXTCOLOR",(0,0),(-1,0),colors.white),("GRID",(0,0),(-1,-1),.3,colors.HexColor("#DCE4EF")),
        ("FONTSIZE",(0,0),(-1,-1),6.2),("VALIGN",(0,0),(-1,-1),"MIDDLE"),("PADDING",(0,0),(-1,-1),4)]))
    story.append(table)
    doc.build(story)
    return destino
