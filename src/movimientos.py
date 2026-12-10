import sys
"""Registro persistente de movimientos de inventario mediante SQLite."""
import sqlite3
from datetime import datetime
from pathlib import Path

BASE_DIR = (Path(sys.executable).resolve().parent if getattr(sys, "frozen", False)
            else Path(__file__).resolve().parent.parent)
DB_PATH = BASE_DIR / "data" / "movimientos.db"


def _conexion():
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("""CREATE TABLE IF NOT EXISTS movimientos (
        id INTEGER PRIMARY KEY AUTOINCREMENT, origen TEXT NOT NULL,
        codigo TEXT NOT NULL, producto TEXT NOT NULL,
        tipo TEXT NOT NULL CHECK(tipo IN ('Entrada','Salida')),
        cantidad INTEGER NOT NULL CHECK(cantidad > 0),
        motivo TEXT NOT NULL, fecha TEXT NOT NULL)""")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_movimientos_origen_codigo ON movimientos(origen,codigo)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_movimientos_fecha ON movimientos(fecha)")
    conn.commit()
    return conn


def aplicar_movimientos(productos, origen):
    conn = _conexion()
    try:
        rows = conn.execute("""SELECT codigo,
            SUM(CASE WHEN tipo='Entrada' THEN cantidad ELSE -cantidad END) AS ajuste
            FROM movimientos WHERE origen=? GROUP BY codigo""", (str(origen),)).fetchall()
        ajustes = {str(row["codigo"]): int(row["ajuste"] or 0) for row in rows}
    finally:
        conn.close()
    resultado = []
    for producto in productos:
        item = dict(producto)
        codigo = str(item.get("codigo", "")).strip()
        base = int(float(item.get("stock") or 0))
        item["stock_excel"] = base
        item["stock"] = base + ajustes.get(codigo, 0)
        resultado.append(item)
    return resultado


def registrar_movimiento(origen, codigo, producto, tipo, cantidad, motivo, stock_actual):
    tipo = str(tipo).strip().title()
    cantidad = int(cantidad)
    if tipo not in ("Entrada", "Salida"):
        raise ValueError("El tipo debe ser Entrada o Salida.")
    if cantidad <= 0:
        raise ValueError("La cantidad debe ser mayor que cero.")
    if not str(motivo).strip():
        raise ValueError("El motivo es obligatorio.")
    if tipo == "Salida" and cantidad > int(stock_actual):
        raise ValueError(f"Stock insuficiente. Disponible: {int(stock_actual)} unidades.")
    conn = _conexion()
    try:
        conn.execute("""INSERT INTO movimientos
            (origen,codigo,producto,tipo,cantidad,motivo,fecha)
            VALUES(?,?,?,?,?,?,?)""",
            (str(origen), str(codigo), str(producto), tipo, cantidad,
             str(motivo).strip(), datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
        conn.commit()
    finally:
        conn.close()


def listar_movimientos(origen, filtro="Todos", limite=1000, codigo=None,
                       fecha_desde=None, fecha_hasta=None):
    """Filtra por tipo, código y fechas ISO (AAAA-MM-DD)."""
    conn = _conexion()
    try:
        sql = "SELECT * FROM movimientos WHERE origen=?"
        params = [str(origen)]
        if filtro in ("Entrada", "Salida"):
            sql += " AND tipo=?"
            params.append(filtro)
        if codigo:
            sql += " AND codigo=?"
            params.append(str(codigo))
        if fecha_desde:
            sql += " AND substr(fecha,1,10)>=?"
            params.append(str(fecha_desde))
        if fecha_hasta:
            sql += " AND substr(fecha,1,10)<=?"
            params.append(str(fecha_hasta))
        sql += " ORDER BY id DESC LIMIT ?"
        params.append(int(limite))
        return [dict(row) for row in conn.execute(sql, params).fetchall()]
    finally:
        conn.close()


def obtener_resumen_movimientos(origen):
    conn = _conexion()
    try:
        row = conn.execute("""SELECT
            COALESCE(SUM(CASE WHEN tipo='Entrada' THEN cantidad ELSE 0 END),0) entradas,
            COALESCE(SUM(CASE WHEN tipo='Salida' THEN cantidad ELSE 0 END),0) salidas,
            COUNT(*) movimientos FROM movimientos WHERE origen=?""", (str(origen),)).fetchone()
        return {k: int(row[k] or 0) for k in ("entradas", "salidas", "movimientos")}
    finally:
        conn.close()
