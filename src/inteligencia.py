import sys
"""Configuración, pronóstico de agotamiento y reportes de inteligencia de inventario."""
import sqlite3
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from reportlab.lib import colors
from reportlab.lib.pagesizes import landscape, A4
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet

BASE_DIR = (Path(sys.executable).resolve().parent if getattr(sys, "frozen", False)
            else Path(__file__).resolve().parent.parent)
DB_PATH = BASE_DIR / "data" / "inteligencia.db"
CONFIG_DEFAULT = {
    "alerta_agotado": True,
    "alerta_stock_bajo": True,
    "alerta_margen_negativo": True,
    "dias_analisis": 30,
    "dias_cobertura": 30,
}


def _conexion():
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("""CREATE TABLE IF NOT EXISTS configuracion (
        clave TEXT PRIMARY KEY, valor TEXT NOT NULL, actualizado_en TEXT NOT NULL
    )""")
    conn.commit()
    return conn


def obtener_configuracion():
    conn = _conexion()
    try:
        guardados = {r["clave"]: r["valor"] for r in conn.execute("SELECT clave,valor FROM configuracion")}
        config = dict(CONFIG_DEFAULT)
        for clave in ("alerta_agotado", "alerta_stock_bajo", "alerta_margen_negativo"):
            if clave in guardados:
                config[clave] = guardados[clave] == "1"
        for clave in ("dias_analisis", "dias_cobertura"):
            if clave in guardados:
                try:
                    config[clave] = max(1, min(365, int(guardados[clave])))
                except ValueError:
                    pass
        return config
    finally:
        conn.close()


def guardar_configuracion(config):
    actual = dict(CONFIG_DEFAULT)
    actual.update(config or {})
    for clave in ("alerta_agotado", "alerta_stock_bajo", "alerta_margen_negativo"):
        actual[clave] = bool(actual[clave])
    for clave in ("dias_analisis", "dias_cobertura"):
        try:
            actual[clave] = int(actual[clave])
        except (TypeError, ValueError):
            raise ValueError(f"{clave} debe ser un número entero.")
        if not 1 <= actual[clave] <= 365:
            raise ValueError(f"{clave} debe estar entre 1 y 365 días.")
    conn = _conexion()
    try:
        ahora = datetime.now().isoformat(timespec="seconds")
        for clave, valor in actual.items():
            serializado = ("1" if valor else "0") if isinstance(valor, bool) else str(valor)
            conn.execute("""INSERT INTO configuracion(clave,valor,actualizado_en) VALUES(?,?,?)
                ON CONFLICT(clave) DO UPDATE SET valor=excluded.valor, actualizado_en=excluded.actualizado_en""",
                (clave, serializado, ahora))
        conn.commit()
    finally:
        conn.close()
    return actual


def calcular_predicciones(productos, origen, movimientos, fecha_hoy=None):
    """Estima consumo diario a partir de salidas históricas y calcula cobertura."""
    config = obtener_configuracion()
    hoy = fecha_hoy or date.today()
    inicio = hoy - timedelta(days=config["dias_analisis"] - 1)
    salidas = {}
    for mov in movimientos:
        if mov.get("tipo") != "Salida":
            continue
        try:
            fecha_mov = datetime.strptime(str(mov.get("fecha", ""))[:10], "%Y-%m-%d").date()
        except ValueError:
            continue
        if inicio <= fecha_mov <= hoy:
            codigo = str(mov.get("codigo", ""))
            salidas[codigo] = salidas.get(codigo, 0) + int(mov.get("cantidad") or 0)
    resultado = []
    dias = config["dias_analisis"]
    for p in productos:
        codigo = str(p.get("codigo", ""))
        stock = max(0, int(float(p.get("stock") or 0)))
        consumo = salidas.get(codigo, 0)
        promedio = consumo / dias
        agotamiento = round(stock / promedio, 1) if promedio > 0 else None
        sugerido = max(0, int(round(promedio * config["dias_cobertura"] - stock + 0.4999))) if promedio > 0 else 0
        resultado.append({
            "codigo": codigo, "producto": str(p.get("nombre") or codigo),
            "stock": stock, "salidas_periodo": consumo,
            "consumo_diario": round(promedio, 2),
            "dias_restantes": agotamiento,
            "reposicion_sugerida": sugerido,
            "estado": ("Sin stock" if stock <= 0 else
                       "Agotamiento próximo" if agotamiento is not None and agotamiento <= 7 else
                       "Vigilar" if agotamiento is not None and agotamiento <= 15 else
                       "Sin consumo registrado" if promedio == 0 else "Estable")
        })
    return sorted(resultado, key=lambda x: (x["dias_restantes"] is None, x["dias_restantes"] or 999999, x["producto"].lower()))


def exportar_reporte_inteligencia(alertas, predicciones, destino):
    """Genera un Excel con alertas y pronóstico de consumo."""
    destino = Path(destino)
    destino.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Alertas"
    ws.append(["Código", "Producto", "Tipo", "Prioridad", "Estado", "Stock", "Mínimo", "Detectada", "Observaciones"])
    for a in alertas:
        ws.append([a.get("codigo"), a.get("producto"), a.get("tipo"), a.get("prioridad"),
                   a.get("estado"), a.get("stock"), a.get("stock_minimo"), a.get("creada_en"), a.get("observaciones")])
    wp = wb.create_sheet("Predicción")
    wp.append(["Código", "Producto", "Stock", "Salidas analizadas", "Consumo diario", "Días estimados", "Reposición sugerida", "Estado"])
    for p in predicciones:
        wp.append([p["codigo"], p["producto"], p["stock"], p["salidas_periodo"], p["consumo_diario"],
                   p["dias_restantes"] if p["dias_restantes"] is not None else "Sin datos",
                   p["reposicion_sugerida"], p["estado"]])
    for hoja in wb.worksheets:
        hoja.freeze_panes = "A2"
        hoja.auto_filter.ref = hoja.dimensions
        for cell in hoja[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="2563EB")
            cell.alignment = Alignment(horizontal="center")
        for columna in hoja.columns:
            letra = columna[0].column_letter
            ancho = min(38, max(12, max(len(str(c.value or "")) for c in columna) + 2))
            hoja.column_dimensions[letra].width = ancho
    wb.save(destino)
    return destino


def exportar_reporte_inteligencia_pdf(alertas, predicciones, destino):
    destino = Path(destino)
    destino.parent.mkdir(parents=True, exist_ok=True)
    doc = SimpleDocTemplate(str(destino), pagesize=landscape(A4), rightMargin=28, leftMargin=28, topMargin=28, bottomMargin=28)
    estilos = getSampleStyleSheet()
    elementos = [Paragraph("Termicoud AutoReport · Inteligencia de inventario", estilos["Title"]),
                 Paragraph(f"Generado: {datetime.now():%Y-%m-%d %H:%M} · Alertas: {len(alertas)} · Productos analizados: {len(predicciones)}", estilos["Normal"]),
                 Spacer(1, 14), Paragraph("Alertas registradas", estilos["Heading2"])]
    datos = [["Código", "Producto", "Incidencia", "Prioridad", "Estado", "Stock", "Mínimo"]]
    datos += [[str(a.get(k, "")) for k in ("codigo", "producto", "tipo", "prioridad", "estado", "stock", "stock_minimo")] for a in alertas]
    if len(datos) == 1:
        datos.append(["—", "Sin alertas", "—", "—", "—", "—", "—"])
    tabla = Table(datos, repeatRows=1)
    tabla.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#2563EB")),("TEXTCOLOR",(0,0),(-1,0),colors.white),
        ("GRID",(0,0),(-1,-1),.35,colors.HexColor("#DCE3EF")),("FONTSIZE",(0,0),(-1,-1),8),("VALIGN",(0,0),(-1,-1),"TOP")]))
    elementos += [tabla, Spacer(1, 14), Paragraph("Pronóstico de agotamiento y reposición", estilos["Heading2"])]
    datos = [["Código", "Producto", "Stock", "Salidas", "Consumo/día", "Días estimados", "Reposición", "Estado"]]
    for p in predicciones:
        datos.append([p["codigo"], p["producto"], str(p["stock"]), str(p["salidas_periodo"]),
                      str(p["consumo_diario"]), str(p["dias_restantes"] if p["dias_restantes"] is not None else "Sin datos"),
                      str(p["reposicion_sugerida"]), p["estado"]])
    if len(datos) == 1:
        datos.append(["—", "Sin productos", "—", "—", "—", "—", "—", "—"])
    tabla = Table(datos, repeatRows=1)
    tabla.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#17243A")),("TEXTCOLOR",(0,0),(-1,0),colors.white),
        ("GRID",(0,0),(-1,-1),.35,colors.HexColor("#DCE3EF")),("FONTSIZE",(0,0),(-1,-1),7),("VALIGN",(0,0),(-1,-1),"TOP")]))
    elementos.append(tabla)
    doc.build(elementos)
    return destino
