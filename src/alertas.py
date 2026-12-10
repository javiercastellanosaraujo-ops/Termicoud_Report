import sys
"""Persistencia y reglas de alertas inteligentes de inventario."""
import sqlite3
from datetime import datetime
from pathlib import Path

BASE_DIR = (Path(sys.executable).resolve().parent if getattr(sys, "frozen", False)
            else Path(__file__).resolve().parent.parent)
DB_PATH = BASE_DIR / "data" / "alertas.db"


def _conexion():
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    conexion = sqlite3.connect(DB_PATH)
    conexion.row_factory = sqlite3.Row
    conexion.execute("""
        CREATE TABLE IF NOT EXISTS alertas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            codigo TEXT NOT NULL, producto TEXT NOT NULL,
            categoria TEXT NOT NULL DEFAULT '', tipo TEXT NOT NULL,
            prioridad TEXT NOT NULL, mensaje TEXT NOT NULL,
            stock INTEGER NOT NULL DEFAULT 0, stock_minimo INTEGER NOT NULL DEFAULT 0,
            estado TEXT NOT NULL DEFAULT 'Activa',
            creada_en TEXT NOT NULL, actualizada_en TEXT NOT NULL, resuelta_en TEXT,
            atendida_en TEXT, observaciones TEXT NOT NULL DEFAULT ''
        )
    """)
    # Migración compatible con bases de datos creadas en versiones anteriores.
    columnas = {fila["name"] for fila in conexion.execute("PRAGMA table_info(alertas)")}
    if "atendida_en" not in columnas:
        conexion.execute("ALTER TABLE alertas ADD COLUMN atendida_en TEXT")
    if "observaciones" not in columnas:
        conexion.execute("ALTER TABLE alertas ADD COLUMN observaciones TEXT NOT NULL DEFAULT ''")
    conexion.execute("CREATE INDEX IF NOT EXISTS idx_alertas_estado ON alertas(estado, prioridad, creada_en)")
    conexion.commit()
    return conexion


def _numero(valor):
    try:
        return float(valor or 0)
    except (TypeError, ValueError):
        return 0.0


def _reglas(producto, config=None):
    if config is None:
        from inteligencia import obtener_configuracion
        config = obtener_configuracion()
    stock = int(_numero(producto.get("stock")))
    minimo = int(_numero(producto.get("min_stock")))
    costo = _numero(producto.get("precio_compra"))
    venta = _numero(producto.get("precio_venta"))
    alertas = []
    if config["alerta_agotado"] and stock <= 0:
        alertas.append(("agotado", "Crítica", "Producto agotado: no quedan unidades disponibles."))
    elif config["alerta_stock_bajo"] and stock > 0 and stock <= minimo:
        alertas.append(("stock_bajo", "Alta", f"Existencias por debajo del mínimo: {stock} unidades; mínimo {minimo}."))
    if config["alerta_margen_negativo"] and venta < costo:
        alertas.append(("margen_negativo", "Alta", f"El precio de venta ({venta:,.2f}) es inferior al costo ({costo:,.2f})."))
    return alertas


def sincronizar_alertas(productos):
    """Crea alertas nuevas, conserva las atendidas y resuelve condiciones corregidas."""
    from inteligencia import obtener_configuracion
    config = obtener_configuracion()
    presentes = set()
    creadas = 0
    resueltas = 0
    ahora = datetime.now().isoformat(timespec="seconds")
    conexion = _conexion()
    try:
        # Conserva el registro más reciente de cada incidencia abierta.
        # Los duplicados antiguos se archivan; no se borran ni se cuentan como resueltos.
        duplicados = conexion.execute(
            """SELECT codigo, tipo, GROUP_CONCAT(id) AS ids, COUNT(*) AS total
               FROM alertas WHERE estado IN ('Activa','Atendida')
               GROUP BY codigo, tipo HAVING COUNT(*) > 1"""
        ).fetchall()
        for grupo in duplicados:
            filas = conexion.execute(
                """SELECT id FROM alertas WHERE codigo=? AND tipo=?
                   AND estado IN ('Activa','Atendida') ORDER BY id DESC""",
                (grupo["codigo"], grupo["tipo"])
            ).fetchall()
            for duplicada in filas[1:]:
                conexion.execute(
                    """UPDATE alertas SET estado='Duplicada', actualizada_en=?
                       WHERE id=?""",
                    (ahora, duplicada["id"])
                )
        for producto in productos:
            codigo = str(producto.get("codigo", "")).strip()
            if not codigo:
                continue
            nombre = str(producto.get("nombre") or codigo)
            categoria = str(producto.get("categoria") or "Sin categoría")
            stock = int(_numero(producto.get("stock")))
            minimo = int(_numero(producto.get("min_stock")))
            for tipo, prioridad, mensaje in _reglas(producto, config):
                clave = (codigo, tipo)
                presentes.add(clave)
                fila = conexion.execute(
                    """SELECT id, estado FROM alertas WHERE codigo=? AND tipo=?
                       AND estado IN ('Activa','Atendida') ORDER BY id DESC LIMIT 1""", clave
                ).fetchone()
                if fila:
                    conexion.execute(
                        """UPDATE alertas SET producto=?, categoria=?, prioridad=?, mensaje=?,
                           stock=?, stock_minimo=?, actualizada_en=? WHERE id=?""",
                        (nombre, categoria, prioridad, mensaje, stock, minimo, ahora, fila["id"])
                    )
                else:
                    conexion.execute(
                        """INSERT INTO alertas
                           (codigo,producto,categoria,tipo,prioridad,mensaje,stock,stock_minimo,
                            estado,creada_en,actualizada_en)
                           VALUES (?,?,?,?,?,?,?,?,'Activa',?,?)""",
                        (codigo,nombre,categoria,tipo,prioridad,mensaje,stock,minimo,ahora,ahora)
                    )
                    creadas += 1
        abiertas = conexion.execute(
            "SELECT id,codigo,tipo FROM alertas WHERE estado IN ('Activa','Atendida')"
        ).fetchall()
        for fila in abiertas:
            if (fila["codigo"], fila["tipo"]) not in presentes:
                conexion.execute(
                    "UPDATE alertas SET estado='Resuelta',actualizada_en=?,resuelta_en=? WHERE id=?",
                    (ahora,ahora,fila["id"])
                )
                resueltas += 1
        conexion.commit()
        return {"nuevas": creadas, "resueltas": resueltas}
    finally:
        conexion.close()


def listar_alertas(filtro="Todas"):
    conexion = _conexion()
    try:
        consulta = "SELECT * FROM alertas"
        condiciones = []
        if filtro == "Pendientes":
            condiciones.append("estado IN ('Activa','Atendida')")
        elif filtro == "Activas":
            condiciones.append("estado='Activa'")
        elif filtro == "Atendidas":
            condiciones.append("estado='Atendida'")
        elif filtro == "Resueltas (historial)":
            condiciones.append("estado='Resuelta'")
        elif filtro == "Críticas":
            condiciones.append("prioridad='Crítica' AND estado IN ('Activa','Atendida')")
        elif filtro == "Prioridad alta":
            condiciones.append("prioridad='Alta' AND estado IN ('Activa','Atendida')")
        elif filtro == "Duplicadas archivadas":
            condiciones.append("estado='Duplicada'")
        if condiciones:
            consulta += " WHERE " + " AND ".join(condiciones)
        consulta += """ ORDER BY CASE estado WHEN 'Activa' THEN 0 WHEN 'Atendida' THEN 1
                       WHEN 'Resuelta' THEN 2 ELSE 3 END,
                       CASE prioridad WHEN 'Crítica' THEN 0 WHEN 'Alta' THEN 1 ELSE 2 END,
                       creada_en DESC"""
        return [dict(fila) for fila in conexion.execute(consulta).fetchall()]
    finally:
        conexion.close()


def obtener_resumen():
    conexion = _conexion()
    try:
        fila = conexion.execute("""
            SELECT SUM(CASE WHEN estado='Activa' THEN 1 ELSE 0 END) AS activas,
                   SUM(CASE WHEN estado='Atendida' THEN 1 ELSE 0 END) AS atendidas,
                   SUM(CASE WHEN estado IN ('Activa','Atendida') AND prioridad='Crítica' THEN 1 ELSE 0 END) AS criticas,
                   SUM(CASE WHEN estado='Resuelta' THEN 1 ELSE 0 END) AS resueltas
            FROM alertas
        """).fetchone()
        return {k: int(fila[k] or 0) for k in ("activas","atendidas","criticas","resueltas")}
    finally:
        conexion.close()


def marcar_atendida(alerta_id, observaciones):
    """Registra la acción realizada y cambia una alerta activa a atendida."""
    ahora = datetime.now().isoformat(timespec="seconds")
    conexion = _conexion()
    try:
        cursor = conexion.execute(
            """UPDATE alertas SET estado='Atendida', observaciones=?,
               atendida_en=?, actualizada_en=?
               WHERE id=? AND estado='Activa'""",
            (str(observaciones).strip(), ahora, ahora, int(alerta_id))
        )
        conexion.commit()
        return cursor.rowcount > 0
    finally:
        conexion.close()


def obtener_alerta(alerta_id):
    """Devuelve el detalle y la trazabilidad de una alerta."""
    conexion = _conexion()
    try:
        fila = conexion.execute(
            "SELECT * FROM alertas WHERE id=?", (int(alerta_id),)
        ).fetchone()
        return dict(fila) if fila else None
    finally:
        conexion.close()
