import sys
import os
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
from datetime import datetime

from main import cargar_inventario, cargar_excel, calcular_metricas, generar_pdf
from alertas import sincronizar_alertas, listar_alertas, obtener_resumen, marcar_atendida, obtener_alerta
from inteligencia import (
    obtener_configuracion, guardar_configuracion, calcular_predicciones,
    exportar_reporte_inteligencia, exportar_reporte_inteligencia_pdf
)
from productos_ui import abrir_gestion_productos
from rentabilidad import analizar_rentabilidad, exportar_excel as exportar_rentabilidad_excel, exportar_pdf as exportar_rentabilidad_pdf


# ---------------- CONFIGURACIÓN ----------------

BASE_DIR = (Path(sys.executable).resolve().parent if getattr(sys, "frozen", False)
            else Path(__file__).resolve().parent.parent)

AZUL = "#2563EB"
AZUL_OSCURO = "#0B1220"
PANEL = "#17243A"
FONDO = "#F4F7FC"
BLANCO = "#FFFFFF"
TEXTO = "#101828"
GRIS = "#667085"
ROJO = "#DC4C4C"
VERDE = "#15966A"
VIOLETA = "#7357E8"
BORDE = "#E5EAF2"
FONDO_SUAVE = "#EEF3FB"

def ajustar_ventana(ventana_obj, ancho_deseado=1180, alto_deseado=780,
                    ancho_minimo=780, alto_minimo=540, maximizar=False):
    """Adapta una ventana a la resolución disponible y al escalado de Windows."""
    try:
        ventana_obj.update_idletasks()
        pantalla_ancho = ventana_obj.winfo_screenwidth()
        pantalla_alto = ventana_obj.winfo_screenheight()
        margen = 48
        ancho = max(640, min(ancho_deseado, pantalla_ancho - margen))
        alto = max(480, min(alto_deseado, pantalla_alto - margen))
        ventana_obj.minsize(min(ancho_minimo, ancho), min(alto_minimo, alto))
        x = max(0, (pantalla_ancho - ancho) // 2)
        y = max(0, (pantalla_alto - alto) // 2)
        ventana_obj.geometry(str(ancho) + "x" + str(alto) + "+" + str(x) + "+" + str(y))
        if maximizar and sys.platform.startswith("win"):
            ventana_obj.after(120, lambda: ventana_obj.state("zoomed"))
    except tk.TclError:
        pass



archivo_seleccionado = BASE_DIR / "data" / "inventario.xlsx"
actualizar_historial = None




# ---------------- MOVIMIENTOS DE INVENTARIO ----------------
from movimientos import aplicar_movimientos, registrar_movimiento, listar_movimientos, obtener_resumen_movimientos
from reportes_movimientos import (
    exportar_movimientos_excel, exportar_movimientos_pdf,
    crear_respaldo_movimientos, validar_fechas
)


def cargar_productos_con_movimientos():
    """Carga el Excel base y aplica el saldo acumulado de SQLite para ese archivo."""
    productos = cargar_excel(archivo_seleccionado)
    return aplicar_movimientos(productos, str(archivo_seleccionado.resolve()))


def abrir_movimientos_inventario():
    """Registra, filtra, exporta y respalda los movimientos de inventario."""
    try:
        productos = cargar_productos_con_movimientos()
    except Exception as error:
        messagebox.showerror("Movimientos de inventario", str(error), parent=ventana)
        return

    dialogo = tk.Toplevel(ventana)
    dialogo.title("Movimientos de inventario | Termicoud AutoReport")
    ajustar_ventana(dialogo, 1240, 820, 820, 560)
    dialogo.configure(bg=FONDO)

    encabezado = tk.Frame(dialogo, bg=FONDO)
    encabezado.pack(fill="x", padx=24, pady=(16, 9))
    tk.Label(encabezado, text="CONTROL DE EXISTENCIAS / INVENTARIO",
             font=("Segoe UI", 8, "bold"), fg=AZUL, bg=FONDO).pack(anchor="w")
    tk.Label(encabezado, text="Movimientos de inventario",
             font=("Segoe UI", 22, "bold"), fg=TEXTO, bg=FONDO).pack(anchor="w")
    tk.Label(encabezado, text="Registro, consulta, exportación y respaldo de operaciones.",
             font=("Segoe UI", 9), fg=GRIS, bg=FONDO).pack(anchor="w")

    resumen_frame = tk.Frame(dialogo, bg=FONDO)
    resumen_frame.pack(fill="x", padx=20, pady=(0, 9))
    resumen_labels = {}
    for key, titulo, color in [
        ("entradas", "Unidades ingresadas", VERDE),
        ("salidas", "Unidades retiradas", ROJO),
        ("movimientos", "Movimientos registrados", AZUL)
    ]:
        card = tk.Frame(resumen_frame, bg=BLANCO, padx=14, pady=9,
                        highlightthickness=1, highlightbackground=BORDE)
        card.pack(side="left", fill="both", expand=True, padx=6)
        tk.Label(card, text=titulo.upper(), font=("Segoe UI", 8, "bold"),
                 fg=GRIS, bg=BLANCO).pack(anchor="w")
        label = tk.Label(card, text="0", font=("Segoe UI", 19, "bold"),
                         fg=color, bg=BLANCO)
        label.pack(anchor="w", pady=(3, 0))
        resumen_labels[key] = label

    formulario = tk.Frame(dialogo, bg=BLANCO, padx=16, pady=11,
                          highlightthickness=1, highlightbackground=BORDE)
    formulario.pack(fill="x", padx=25, pady=(0, 9))
    tk.Label(formulario, text="Registrar movimiento", font=("Segoe UI", 11, "bold"),
             fg=TEXTO, bg=BLANCO).grid(row=0, column=0, columnspan=5, sticky="w", pady=(0, 8))
    productos_por_codigo = {str(p.get("codigo")): p for p in productos}
    opciones = [f'{p.get("codigo")} · {p.get("nombre")}' for p in productos]
    codigo_por_opcion = {f'{p.get("codigo")} · {p.get("nombre")}': str(p.get("codigo")) for p in productos}

    tk.Label(formulario, text="Producto", bg=BLANCO, fg=GRIS).grid(row=1, column=0, sticky="w")
    selector = ttk.Combobox(formulario, values=opciones, state="readonly", width=31)
    selector.grid(row=2, column=0, sticky="ew", padx=(0, 9))
    if opciones:
        selector.current(0)
    tk.Label(formulario, text="Tipo", bg=BLANCO, fg=GRIS).grid(row=1, column=1, sticky="w")
    tipo = ttk.Combobox(formulario, values=["Entrada", "Salida"], state="readonly", width=10)
    tipo.grid(row=2, column=1, sticky="ew", padx=(0, 9))
    tipo.set("Entrada")
    tk.Label(formulario, text="Cantidad", bg=BLANCO, fg=GRIS).grid(row=1, column=2, sticky="w")
    cantidad = tk.Entry(formulario, font=("Segoe UI", 10), width=10, relief="solid", bd=1)
    cantidad.grid(row=2, column=2, sticky="ew", padx=(0, 9), ipady=5)
    tk.Label(formulario, text="Motivo / referencia", bg=BLANCO, fg=GRIS).grid(row=1, column=3, sticky="w")
    motivo = tk.Entry(formulario, font=("Segoe UI", 10), relief="solid", bd=1)
    motivo.grid(row=2, column=3, sticky="ew", padx=(0, 9), ipady=5)
    formulario.grid_columnconfigure(0, weight=3)
    formulario.grid_columnconfigure(3, weight=3)

    panel = tk.Frame(dialogo, bg=BLANCO, padx=15, pady=11,
                     highlightthickness=1, highlightbackground=BORDE)
    panel.pack(fill="both", expand=True, padx=25, pady=(0, 15))
    tk.Label(panel, text="Historial de movimientos", font=("Segoe UI", 11, "bold"),
             fg=TEXTO, bg=BLANCO).pack(anchor="w", pady=(0, 7))

    filtros = tk.Frame(panel, bg=BLANCO)
    filtros.pack(fill="x", pady=(0, 9))
    tk.Label(filtros, text="Desde (AAAA-MM-DD)", bg=BLANCO, fg=GRIS).grid(row=0, column=0, sticky="w")
    fecha_desde = tk.Entry(filtros, width=14, relief="solid", bd=1)
    fecha_desde.grid(row=1, column=0, padx=(0, 8), ipady=4)
    tk.Label(filtros, text="Hasta (AAAA-MM-DD)", bg=BLANCO, fg=GRIS).grid(row=0, column=1, sticky="w")
    fecha_hasta = tk.Entry(filtros, width=14, relief="solid", bd=1)
    fecha_hasta.grid(row=1, column=1, padx=(0, 8), ipady=4)
    tk.Label(filtros, text="Producto", bg=BLANCO, fg=GRIS).grid(row=0, column=2, sticky="w")
    filtro_producto = ttk.Combobox(filtros, values=["Todos"] + opciones, state="readonly", width=27)
    filtro_producto.set("Todos")
    filtro_producto.grid(row=1, column=2, padx=(0, 8))
    tk.Label(filtros, text="Tipo", bg=BLANCO, fg=GRIS).grid(row=0, column=3, sticky="w")
    filtro_tipo = ttk.Combobox(filtros, values=["Todos", "Entrada", "Salida"], state="readonly", width=10)
    filtro_tipo.set("Todos")
    filtro_tipo.grid(row=1, column=3, padx=(0, 8))

    tabla_frame = tk.Frame(panel, bg=BLANCO)
    tabla_frame.pack(fill="both", expand=True)
    columnas = ("fecha", "codigo", "producto", "tipo", "cantidad", "motivo")
    tabla = ttk.Treeview(tabla_frame, columns=columnas, show="headings")
    titulos = {"fecha": "Fecha", "codigo": "Código", "producto": "Producto",
               "tipo": "Tipo", "cantidad": "Cantidad", "motivo": "Motivo / referencia"}
    anchos = {"fecha": 145, "codigo": 100, "producto": 170, "tipo": 85, "cantidad": 80, "motivo": 240}
    for col in columnas:
        tabla.heading(col, text=titulos[col])
        tabla.column(col, width=anchos[col], minwidth=65,
                     anchor="center" if col in ("fecha", "codigo", "tipo", "cantidad") else "w",
                     stretch=True)
    scroll = ttk.Scrollbar(tabla_frame, orient="vertical", command=tabla.yview)
    tabla.configure(yscrollcommand=scroll.set)
    tabla.pack(side="left", fill="both", expand=True)
    scroll.pack(side="right", fill="y")
    tabla.tag_configure("entrada", foreground=VERDE, background="#F0FDF4")
    tabla.tag_configure("salida", foreground=ROJO, background="#FFF5F5")

    def obtener_registros_filtrados():
        desde, hasta = fecha_desde.get().strip(), fecha_hasta.get().strip()
        validar_fechas(desde or None, hasta or None)
        opcion = filtro_producto.get()
        codigo = codigo_por_opcion.get(opcion) if opcion != "Todos" else None
        return listar_movimientos(
            str(archivo_seleccionado.resolve()), filtro_tipo.get(), 100000,
            codigo=codigo, fecha_desde=desde or None, fecha_hasta=hasta or None
        )

    def refrescar():
        resumen = obtener_resumen_movimientos(str(archivo_seleccionado.resolve()))
        for key, label in resumen_labels.items():
            label.config(text=f'{resumen[key]:,}')
        try:
            registros = obtener_registros_filtrados()
        except ValueError as error:
            messagebox.showwarning("Filtros de fecha", str(error), parent=dialogo)
            return
        tabla.delete(*tabla.get_children())
        for mov in registros:
            tabla.insert("", "end",
                         values=(mov["fecha"], mov["codigo"], mov["producto"],
                                 mov["tipo"], mov["cantidad"], mov["motivo"]),
                         tags=("entrada" if mov["tipo"] == "Entrada" else "salida",))

    def refrescar_datos_completos():
        nonlocal productos, productos_por_codigo
        productos = cargar_productos_con_movimientos()
        productos_por_codigo = {str(p.get("codigo")): p for p in productos}
        refrescar()
        sincronizar_alertas(productos)
        metricas = calcular_metricas(productos)
        actualizar_panel(metricas)
        actualizar_tabla_rentabilidad(metricas)

    def guardar():
        opcion = selector.get()
        if opcion not in codigo_por_opcion:
            messagebox.showwarning("Selecciona un producto", "Elige un producto válido.", parent=dialogo)
            return
        try:
            unidades = int(cantidad.get().strip())
            if unidades <= 0:
                raise ValueError
        except ValueError:
            messagebox.showwarning("Cantidad inválida", "La cantidad debe ser un entero mayor que cero.", parent=dialogo)
            return
        razon = motivo.get().strip()
        if not razon:
            messagebox.showwarning("Falta el motivo", "Indica el motivo o referencia.", parent=dialogo)
            return
        codigo = codigo_por_opcion[opcion]
        producto = productos_por_codigo[codigo]
        try:
            registrar_movimiento(
                str(archivo_seleccionado.resolve()), codigo,
                str(producto.get("nombre", codigo)), tipo.get(), unidades,
                razon, int(float(producto.get("stock") or 0))
            )
            cantidad.delete(0, "end")
            motivo.delete(0, "end")
            refrescar_datos_completos()
            messagebox.showinfo("Movimiento registrado", "El movimiento se guardó y el stock efectivo fue actualizado.", parent=dialogo)
        except Exception as error:
            messagebox.showerror("No se pudo registrar", str(error), parent=dialogo)

    def aplicar_filtros():
        try:
            refrescar()
        except Exception as error:
            messagebox.showerror("No se pudieron aplicar los filtros", str(error), parent=dialogo)

    def limpiar_filtros():
        fecha_desde.delete(0, "end")
        fecha_hasta.delete(0, "end")
        filtro_producto.set("Todos")
        filtro_tipo.set("Todos")
        refrescar()

    def exportar_excel():
        try:
            registros = obtener_registros_filtrados()
            if not registros:
                messagebox.showinfo("Exportar", "No hay movimientos que coincidan con los filtros.", parent=dialogo)
                return
            destino = filedialog.asksaveasfilename(
                parent=dialogo, title="Exportar movimientos a Excel",
                defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")],
                initialfile=f"movimientos_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
            )
            if destino:
                exportar_movimientos_excel(registros, destino)
                messagebox.showinfo("Excel generado", f"Archivo guardado en:\n{destino}", parent=dialogo)
        except Exception as error:
            messagebox.showerror("Error al exportar Excel", str(error), parent=dialogo)

    def exportar_pdf():
        try:
            registros = obtener_registros_filtrados()
            if not registros:
                messagebox.showinfo("Generar PDF", "No hay movimientos que coincidan con los filtros.", parent=dialogo)
                return
            destino = filedialog.asksaveasfilename(
                parent=dialogo, title="Generar reporte PDF",
                defaultextension=".pdf", filetypes=[("PDF", "*.pdf")],
                initialfile=f"reporte_movimientos_{datetime.now():%Y%m%d_%H%M%S}.pdf"
            )
            if destino:
                exportar_movimientos_pdf(registros, destino)
                messagebox.showinfo("PDF generado", f"Reporte guardado en:\n{destino}", parent=dialogo)
        except Exception as error:
            messagebox.showerror("Error al generar PDF", str(error), parent=dialogo)

    def crear_respaldo():
        destino = filedialog.asksaveasfilename(
            parent=dialogo, title="Guardar copia de seguridad",
            defaultextension=".db", filetypes=[("Base SQLite", "*.db")],
            initialfile=f"respaldo_movimientos_{datetime.now():%Y%m%d_%H%M%S}.db"
        )
        if not destino:
            return
        try:
            crear_respaldo_movimientos(destino)
            messagebox.showinfo("Respaldo creado", f"Copia guardada en:\n{destino}", parent=dialogo)
        except Exception as error:
            messagebox.showerror("Error en respaldo", str(error), parent=dialogo)

    tk.Button(formulario, text="Registrar movimiento", command=guardar,
              font=("Segoe UI", 9, "bold"), fg=BLANCO, bg=AZUL,
              relief="flat", padx=12, pady=8).grid(row=2, column=4, sticky="e")
    tk.Button(filtros, text="Aplicar", command=aplicar_filtros,
              font=("Segoe UI", 8, "bold"), fg=BLANCO, bg=AZUL,
              relief="flat", padx=10, pady=6).grid(row=1, column=4, padx=(0, 5))
    tk.Button(filtros, text="Limpiar", command=limpiar_filtros,
              font=("Segoe UI", 8, "bold"), fg=AZUL, bg="#EAF1FF",
              relief="flat", padx=10, pady=6).grid(row=1, column=5, padx=(0, 5))

    acciones = tk.Frame(panel, bg=BLANCO)
    acciones.pack(fill="x", pady=(8, 0))
    tk.Button(acciones, text="Exportar a Excel", command=exportar_excel,
              font=("Segoe UI", 8, "bold"), fg=BLANCO, bg=VERDE,
              relief="flat", padx=12, pady=7).pack(side="left", padx=(0, 7))
    tk.Button(acciones, text="Generar PDF", command=exportar_pdf,
              font=("Segoe UI", 8, "bold"), fg=BLANCO, bg=AZUL,
              relief="flat", padx=12, pady=7).pack(side="left", padx=(0, 7))
    tk.Button(acciones, text="Crear copia de seguridad", command=crear_respaldo,
              font=("Segoe UI", 8, "bold"), fg=VIOLETA, bg="#F0EDFF",
              relief="flat", padx=12, pady=7).pack(side="right")
    refrescar()

# ---------------- VENTANA PRINCIPAL ----------------

ventana = tk.Tk()
ventana.title("Termicoud AutoReport")
ajustar_ventana(ventana, 1360, 860, 820, 560, maximizar=True)
ventana.configure(bg=FONDO)

# Estilos globales: tablas y controles consistentes en toda la aplicación.
estilo = ttk.Style(ventana)
try:
    estilo.theme_use("clam")
except tk.TclError:
    pass
estilo.configure(
    "Treeview",
    background=BLANCO,
    fieldbackground=BLANCO,
    foreground=TEXTO,
    rowheight=34,
    borderwidth=0,
    font=("Segoe UI", 9)
)
estilo.configure(
    "Treeview.Heading",
    background="#E9EFF8",
    foreground="#24334D",
    relief="flat",
    borderwidth=0,
    font=("Segoe UI", 9, "bold"),
    padding=(12, 12)
)
estilo.configure(
    "TButton",
    font=("Segoe UI", 9, "bold"),
    padding=(12, 8),
    relief="flat",
    background="#EAF1FF",
    foreground=AZUL
)
estilo.map(
    "TButton",
    background=[("active", "#DCE8FF"), ("pressed", "#C9DAFF")],
    foreground=[("disabled", "#98A2B3"), ("!disabled", AZUL)]
)
estilo.map(
    "Treeview",
    background=[("selected", "#DBEAFE")],
    foreground=[("selected", "#1D4ED8")]
)
estilo.configure(
    "TCombobox",
    fieldbackground=BLANCO,
    background=BLANCO,
    foreground=TEXTO,
    padding=6,
    arrowsize=14
)
estilo.configure("Vertical.TScrollbar", background="#E8EDF5", troughcolor=FONDO, borderwidth=0, arrowsize=12)
estilo.configure(
    "Inventario.Treeview",
    background=BLANCO,
    fieldbackground=BLANCO,
    foreground=TEXTO,
    rowheight=36,
    borderwidth=0,
    font=("Segoe UI", 9)
)
estilo.configure(
    "Inventario.Treeview.Heading",
    background="#E9EFF8",
    foreground="#24334D",
    relief="flat",
    borderwidth=0,
    font=("Segoe UI", 9, "bold"),
    padding=(13, 13)
)
estilo.map(
    "Inventario.Treeview",
    background=[("selected", "#DBEAFE")],
    foreground=[("selected", "#1D4ED8")]
)


# ---------------- FUNCIONES ----------------

def seleccionar_excel():
    global archivo_seleccionado

    ruta = filedialog.askopenfilename(
        title="Seleccionar inventario",
        filetypes=[
            ("Archivos Excel", "*.xlsx"),
            ("Todos los archivos", "*.*")
        ]
    )

    if ruta:
        archivo_seleccionado = Path(ruta)
        etiqueta_archivo.config(
            text=archivo_seleccionado.name,
            fg=VERDE
        )
        cargar_datos()


def cargar_datos():
    global archivo_seleccionado

    try:
        if not archivo_seleccionado.exists():
            raise FileNotFoundError("No se encontró el Excel seleccionado.")

        productos = cargar_productos_con_movimientos()
        # La sincronización no debe impedir la carga del panel si falla SQLite.
        try:
            sincronizar_alertas(productos)
        except Exception as error_alertas:
            print(f"No se pudieron sincronizar las alertas: {error_alertas}")

        metricas = calcular_metricas(productos)
        actualizar_panel(metricas)
        actualizar_tabla_rentabilidad(metricas)

        estado.config(
            text="Inventario cargado correctamente",
            fg=VERDE
        )

    except Exception as error:
        messagebox.showerror("Error al cargar Excel", str(error))
        estado.config(text="No se pudo cargar el inventario", fg=ROJO)



def actualizar_panel(metricas):
    tarjeta_productos.config(text=f'{metricas["total_productos"]:,}')
    tarjeta_unidades.config(text=f'{metricas["unidades"]:,}')
    tarjeta_valor.config(text=f'${metricas["valor_compra"]:,.2f}')
    tarjeta_alertas.config(text=str(len(metricas["bajo_stock"])))
    tarjeta_venta.config(text=f'${metricas["valor_venta"]:,.2f}')
    tarjeta_ganancia.config(text=f'${metricas["ganancia_potencial"]:,.2f}')


def actualizar_tabla_rentabilidad(metricas):
    tabla_rentabilidad.delete(
        *tabla_rentabilidad.get_children()
    )

    tabla_rentabilidad.tag_configure("fila_par", background="#F7F9FC")
    tabla_rentabilidad.tag_configure("fila_impar", background=BLANCO)
    for indice, producto in enumerate(metricas["productos_mas_rentables"]):
        tabla_rentabilidad.insert(
            "",
            "end",
            tags=("fila_par" if indice % 2 == 0 else "fila_impar",),
            values=(
                producto["codigo"],
                producto["nombre"],
                producto["stock"],
                f'${producto["ganancia"]:,.2f}'
            )
        )


def abrir_rentabilidad_detallada():
    """Panel ejecutivo de rentabilidad comercial y utilidad neta estimada."""
    try:
        productos = cargar_productos_con_movimientos()
        analisis = analizar_rentabilidad(productos, margen_objetivo=30)
    except Exception as error:
        messagebox.showerror("Rentabilidad", str(error), parent=ventana)
        return

    def moneda(valor):
        return f"${float(valor or 0):,.2f}"

    def color_resultado(valor):
        return ROJO if float(valor or 0) < 0 else VERDE

    detalle = tk.Toplevel(ventana)
    detalle.title("Rentabilidad detallada | Termicoud AutoReport")
    ajustar_ventana(detalle, 1280, 900, 820, 560)
    detalle.configure(bg=FONDO)

    encabezado = tk.Frame(detalle, bg=FONDO)
    encabezado.pack(fill="x", padx=24, pady=(16, 8))
    tk.Label(encabezado, text="ANÁLISIS FINANCIERO / INVENTARIO",
             font=("Segoe UI", 8, "bold"), fg=AZUL, bg=FONDO).pack(anchor="w")
    tk.Label(encabezado, text="Rentabilidad y decisiones comerciales",
             font=("Segoe UI", 22, "bold"), fg=TEXTO, bg=FONDO).pack(anchor="w")
    tk.Label(encabezado,
             text="Estimaciones sobre las existencias actuales. No son ventas realizadas ni utilidad contable definitiva.",
             font=("Segoe UI", 9), fg=GRIS, bg=FONDO).pack(anchor="w", pady=(3, 0))

    barra_acciones = tk.Frame(encabezado, bg=FONDO)
    barra_acciones.pack(anchor="e", pady=(5, 0))

    def exportar_analisis(tipo):
        try:
            extension = ".xlsx" if tipo == "excel" else ".pdf"
            tipos = [("Excel", "*.xlsx")] if tipo == "excel" else [("PDF", "*.pdf")]
            destino = filedialog.asksaveasfilename(
                parent=detalle, title="Exportar análisis de rentabilidad",
                defaultextension=extension, filetypes=tipos,
                initialfile="analisis_rentabilidad" + extension)
            if not destino:
                return
            archivo = (exportar_rentabilidad_excel(analisis, destino) if tipo == "excel"
                       else exportar_rentabilidad_pdf(analisis, destino))
            messagebox.showinfo("Exportación completada", f"Archivo generado correctamente:\n{archivo}", parent=detalle)
        except Exception as error:
            messagebox.showerror("No se pudo exportar", str(error), parent=detalle)

    tk.Button(barra_acciones, text="Exportar Excel", command=lambda: exportar_analisis("excel"),
              font=("Segoe UI", 9, "bold"), fg=AZUL, bg="#EAF1FF",
              relief="flat", padx=13, pady=8, cursor="hand2").pack(side="left", padx=4)
    tk.Button(barra_acciones, text="Exportar PDF", command=lambda: exportar_analisis("pdf"),
              font=("Segoe UI", 9, "bold"), fg=BLANCO, bg=AZUL,
              relief="flat", padx=13, pady=8, cursor="hand2").pack(side="left", padx=4)

    # Parámetros editables: se aplican solo al análisis, nunca al Excel de inventario.
    panel_gastos = tk.Frame(detalle, bg=BLANCO, padx=14, pady=10,
                            highlightthickness=1, highlightbackground=BORDE)
    panel_gastos.pack(fill="x", padx=20, pady=(0, 10))
    tk.Label(panel_gastos, text="Simulador de gastos y comisiones",
             font=("Segoe UI", 10, "bold"), fg=TEXTO, bg=BLANCO).grid(row=0, column=0, columnspan=6, sticky="w")
    tk.Label(panel_gastos, text="Gasto adicional por unidad (USD)", bg=BLANCO, fg=GRIS).grid(row=1, column=0, sticky="w", pady=(6, 2))
    entrada_gasto_extra = tk.Entry(panel_gastos, width=14, relief="solid", bd=1)
    entrada_gasto_extra.insert(0, "0")
    entrada_gasto_extra.grid(row=2, column=0, padx=(0, 14), ipady=4, sticky="w")
    tk.Label(panel_gastos, text="Comisión de venta (%)", bg=BLANCO, fg=GRIS).grid(row=1, column=1, sticky="w", pady=(6, 2))
    entrada_comision = tk.Entry(panel_gastos, width=12, relief="solid", bd=1)
    entrada_comision.insert(0, "0")
    entrada_comision.grid(row=2, column=1, padx=(0, 14), ipady=4, sticky="w")
    tk.Label(panel_gastos, text="Margen neto deseado (%)", bg=BLANCO, fg=GRIS).grid(row=1, column=2, sticky="w", pady=(6, 2))
    entrada_objetivo = tk.Spinbox(panel_gastos, from_=0, to=99, increment=1, width=8, relief="solid", bd=1)
    entrada_objetivo.delete(0, "end")
    entrada_objetivo.insert(0, "30")
    entrada_objetivo.grid(row=2, column=2, padx=(0, 14), ipady=3, sticky="w")
    etiqueta_estado = tk.Label(panel_gastos, text="Los cambios son simulaciones; no alteran los precios guardados.",
                               font=("Segoe UI", 8), fg=GRIS, bg=BLANCO)
    etiqueta_estado.grid(row=2, column=4, sticky="e", padx=8)

    # Zona desplazable para que tablas y gráficos sigan accesibles en pantallas pequeñas.
    zona = tk.Frame(detalle, bg=FONDO)
    zona.pack(fill="both", expand=True, padx=18, pady=(0, 16))
    lienzo = tk.Canvas(zona, bg=FONDO, highlightthickness=0)
    scroll = ttk.Scrollbar(zona, orient="vertical", command=lienzo.yview)
    contenido = tk.Frame(lienzo, bg=FONDO)
    ventana_contenido = lienzo.create_window((0, 0), window=contenido, anchor="nw")
    contenido.bind("<Configure>", lambda _e: lienzo.configure(scrollregion=lienzo.bbox("all")))
    lienzo.bind("<Configure>", lambda e: lienzo.itemconfigure(ventana_contenido, width=e.width))
    lienzo.configure(yscrollcommand=scroll.set)
    lienzo.pack(side="left", fill="both", expand=True)
    scroll.pack(side="right", fill="y")

    resumen = tk.Frame(contenido, bg=FONDO)
    resumen.pack(fill="x", pady=(0, 8))
    tarjetas = {}
    for idx, (clave, titulo) in enumerate([
        ("valor_compra", "Valor de compra"),
        ("valor_venta", "Venta potencial"),
        ("ganancia_potencial", "Ganancia comercial"),
        ("utilidad_neta_potencial", "Utilidad neta estimada"),
        ("margen_global", "Margen comercial"),
        ("margen_neto_global", "Margen neto estimado"),
        ("productos_en_perdida", "Productos con pérdida"),
        ("productos_sin_stock", "Productos sin stock"),
    ]):
        tarjeta = tk.Frame(resumen, bg=BLANCO, padx=13, pady=11,
                           highlightthickness=1, highlightbackground="#DCE5F2")
        tarjeta.grid(row=idx // 4, column=idx % 4, sticky="nsew", padx=4, pady=4)
        resumen.columnconfigure(idx % 4, weight=1)
        tk.Label(tarjeta, text=titulo.upper(), font=("Segoe UI", 8, "bold"),
                 fg=GRIS, bg=BLANCO).pack(anchor="w")
        valor = tk.Label(tarjeta, text="—", font=("Segoe UI", 16, "bold"),
                         fg=AZUL, bg=BLANCO)
        valor.pack(anchor="w", pady=(6, 0))
        tarjetas[clave] = valor

    panel_grafico = tk.Frame(contenido, bg=BLANCO, padx=15, pady=12,
                             highlightthickness=1, highlightbackground=BORDE)
    panel_grafico.pack(fill="x", pady=7)
    fila_grafico = tk.Frame(panel_grafico, bg=BLANCO)
    fila_grafico.pack(fill="x")
    tk.Label(fila_grafico, text="Comparación por categoría",
             font=("Segoe UI", 11, "bold"), fg=TEXTO, bg=BLANCO).pack(side="left")
    modo_grafico = ttk.Combobox(fila_grafico, values=["Utilidad neta estimada", "Ganancia comercial"],
                                state="readonly", width=25)
    modo_grafico.set("Utilidad neta estimada")
    modo_grafico.pack(side="right")
    grafico = tk.Canvas(panel_grafico, height=220, bg=BLANCO, highlightthickness=0)
    grafico.pack(fill="x", pady=(8, 0))

    def dibujar_grafico(_evento=None):
        grafico.delete("all")
        categorias = analisis["categorias"]
        ancho = max(grafico.winfo_width(), 500)
        alto = max(190, 48 * max(1, len(categorias)))
        grafico.configure(height=alto)
        clave = "utilidad_neta_potencial" if modo_grafico.get() == "Utilidad neta estimada" else "ganancia_potencial"
        valores = [float(x[clave]) for x in categorias]
        maximo = max([abs(v) for v in valores] + [1])
        izq, der = 155, 125
        espacio = max(100, ancho - izq - der)
        for n, cat in enumerate(categorias):
            y = 25 + n * 48
            valor = float(cat[clave])
            largo = espacio * abs(valor) / maximo
            grafico.create_text(izq - 10, y + 11, text=cat["categoria"], anchor="e",
                                fill=TEXTO, font=("Segoe UI", 9))
            grafico.create_rectangle(izq, y, izq + espacio, y + 23, fill="#EEF3FB", outline="")
            if valor >= 0:
                grafico.create_rectangle(izq, y, izq + largo, y + 23, fill=VERDE, outline="")
            else:
                grafico.create_rectangle(izq, y, izq + largo, y + 23, fill=ROJO, outline="")
            grafico.create_text(min(izq + espacio + 8, ancho - 8), y + 11,
                                text=moneda(valor), anchor="w",
                                fill=color_resultado(valor), font=("Segoe UI", 9, "bold"))
    modo_grafico.bind("<<ComboboxSelected>>", dibujar_grafico)
    grafico.bind("<Configure>", dibujar_grafico)

    def crear_tabla(titulo, columnas, encabezados, filas, anchos=None, altura=6, vacio=None):
        panel = tk.Frame(contenido, bg=BLANCO, padx=15, pady=12,
                         highlightthickness=1, highlightbackground=BORDE)
        panel.pack(fill="x", pady=7)
        tk.Label(panel, text=titulo, font=("Segoe UI", 11, "bold"),
                 fg=TEXTO, bg=BLANCO).pack(anchor="w", pady=(0, 9))
        tabla = ttk.Treeview(panel, columns=columnas, show="headings", height=max(2, altura))
        for col, head in zip(columnas, encabezados):
            tabla.heading(col, text=head)
            tabla.column(col, width=(anchos or {}).get(col, 120), minwidth=65,
                         anchor="center", stretch=True)
        tabla.pack(fill="x", expand=True)
        tabla.tag_configure("positivo", foreground=VERDE, background="#F0FDF4")
        tabla.tag_configure("negativo", foreground=ROJO, background="#FFF1F0")
        tabla.tag_configure("par", background="#F7F9FC")
        if filas:
            for n, fila in enumerate(filas):
                valor = fila[-1] if fila else ""
                tag = "negativo" if isinstance(valor, (int, float)) and valor < 0 else ("par" if n % 2 == 0 else "")
                tabla.insert("", "end", values=fila, tags=(tag,) if tag else ())
        elif vacio:
            tk.Label(panel, text=vacio, font=("Segoe UI", 9), fg=GRIS, bg=BLANCO).pack(pady=8)
        return tabla

    def refrescar_vista():
        for clave, etiqueta in tarjetas.items():
            if clave in ("productos_en_perdida", "productos_sin_stock"):
                cantidad = len(analisis[clave])
                etiqueta.config(text=str(cantidad), fg=ROJO if cantidad else VERDE)
            elif clave in ("margen_global", "margen_neto_global"):
                valor = analisis[clave]
                etiqueta.config(text=f"{valor:.2f}%", fg=color_resultado(valor))
            else:
                valor = analisis[clave]
                etiqueta.config(text=moneda(valor), fg=color_resultado(valor) if clave == "utilidad_neta_potencial" else AZUL)
        etiqueta_estado.config(
            text=f"Gastos/unidad: {moneda(analisis['gasto_adicional_unitario'])} · Comisión: {analisis['comision_venta_pct']:.2f}% · Margen neto objetivo: {analisis['margen_objetivo']:.2f}%",
            fg=GRIS)
        dibujar_grafico()

    tk.Button(panel_gastos, text="Aplicar simulación",
              command=lambda: aplicar_simulacion(),
              font=("Segoe UI", 9, "bold"), fg=BLANCO, bg=AZUL,
              relief="flat", padx=13, pady=7).grid(row=2, column=3, padx=8)

    def aplicar_simulacion():
        try:
            gasto = float(entrada_gasto_extra.get().strip().replace(",", ".") or 0)
            comision = float(entrada_comision.get().strip().replace(",", ".") or 0)
            objetivo = float(entrada_objetivo.get().strip().replace(",", ".") or 0)
            nuevo = analizar_rentabilidad(productos, margen_objetivo=objetivo,
                gasto_adicional_unitario=gasto, comision_venta_pct=comision)
        except (ValueError, TypeError) as error:
            messagebox.showwarning("Datos no válidos", str(error), parent=detalle)
            return
        analisis.clear()
        analisis.update(nuevo)
        # Recalcular todas las tablas con el nuevo escenario, evitando mostrar datos antiguos.
        for widget in contenido.winfo_children():
            if widget is not resumen and widget is not panel_grafico:
                widget.destroy()
        crear_tabla(
            "Productos que generan pérdida después de gastos",
            ("codigo", "producto", "costo", "precio", "utilidad", "margen"),
            ("Código", "Producto", "Costo", "Precio", "Utilidad/unidad", "Margen neto"),
            [(p["codigo"], p["nombre"], moneda(p["costo_unitario"]), moneda(p["precio_venta"]),
              moneda(p["utilidad_neta_unitaria"]), f'{p["margen_neto"]:.2f}%')
             for p in analisis["productos"] if p["utilidad_neta_unitaria"] < 0],
            {"producto": 220}, altura=5, vacio="No hay productos con pérdida después de los gastos configurados.")
        crear_tabla(
            "Top 10 productos por utilidad neta potencial",
            ("codigo", "producto", "stock", "utilidad", "margen"),
            ("Código", "Producto", "Stock", "Utilidad neta potencial", "Margen neto"),
            [(p["codigo"], p["nombre"], p["stock"], moneda(p["utilidad_neta_potencial"]),
              f'{p["margen_neto"]:.2f}%') for p in analisis["top_rentables"]],
            {"producto": 240, "utilidad": 190}, altura=10, vacio="No hay productos para mostrar.")
        crear_tabla(
            "Productos sin existencias",
            ("codigo", "producto", "categoria", "costo", "precio"),
            ("Código", "Producto", "Categoría", "Costo", "Precio"),
            [(p["codigo"], p["nombre"], p["categoria"], moneda(p["costo_unitario"]), moneda(p["precio_venta"]))
             for p in analisis["productos_sin_stock"]],
            {"producto": 220, "categoria": 160}, altura=5, vacio="Todos los productos tienen existencias.")
        crear_tabla(
            "Rentabilidad por categoría",
            ("categoria", "productos", "unidades", "compra", "venta", "ganancia", "utilidad", "margen"),
            ("Categoría", "Productos", "Unidades", "Compra", "Venta potencial", "Ganancia comercial", "Utilidad neta", "Margen neto"),
            [(p["categoria"], p["productos"], p["unidades"], moneda(p["valor_compra"]),
              moneda(p["valor_venta"]), moneda(p["ganancia_potencial"]),
              moneda(p["utilidad_neta_potencial"]), f'{p["margen_neto"]:.2f}%')
             for p in analisis["categorias"]],
            {"categoria": 140}, altura=5)
        crear_tabla(
            "Simulador de precios para alcanzar el margen neto objetivo",
            ("codigo", "producto", "actual", "margen", "sugerido", "ajuste", "estado"),
            ("Código", "Producto", "Precio actual", "Margen neto actual", "Precio sugerido", "Ajuste", "Estado"),
            [(p["codigo"], p["nombre"], moneda(p["precio_venta"]), f'{p["margen_neto"]:.2f}%',
              moneda(p["precio_sugerido"]), moneda(p["ajuste_precio"]),
              "Sin stock" if p["stock"] <= 0 else p["estado"])
             for p in analisis["productos_bajo_objetivo"]],
            {"producto": 200}, altura=8, vacio="Todos los productos alcanzan el margen neto objetivo.")
        refrescar_vista()
        messagebox.showinfo("Simulación aplicada",
            "Se actualizaron los indicadores, gráficos y tablas. El inventario no fue modificado.",
            parent=detalle)

    # Tablas iniciales, construidas con los valores del análisis al abrir la ventana.
    refrescar_vista()
    aplicar_simulacion_inicial = True
    # Crear las tablas iniciales mediante el mismo flujo de refresco.
    def cargar_tablas_iniciales():
        aplicar_simulacion()
    # No mostrar un diálogo al abrir; inicializar con valores cero de gastos.
    def cargar_tablas_sin_mensaje():
        try:
            nuevo = analizar_rentabilidad(productos, margen_objetivo=30)
            analisis.clear()
            analisis.update(nuevo)
            for widget in contenido.winfo_children():
                if widget is not resumen and widget is not panel_grafico:
                    widget.destroy()
            crear_tabla("Productos que generan pérdida después de gastos",
                ("codigo", "producto", "costo", "precio", "utilidad", "margen"),
                ("Código", "Producto", "Costo", "Precio", "Utilidad/unidad", "Margen neto"),
                [(p["codigo"], p["nombre"], moneda(p["costo_unitario"]), moneda(p["precio_venta"]),
                  moneda(p["utilidad_neta_unitaria"]), f'{p["margen_neto"]:.2f}%')
                 for p in analisis["productos"] if p["utilidad_neta_unitaria"] < 0],
                {"producto": 220}, altura=5, vacio="No hay productos con pérdida después de gastos.")
            crear_tabla("Top 10 productos por utilidad neta potencial",
                ("codigo", "producto", "stock", "utilidad", "margen"),
                ("Código", "Producto", "Stock", "Utilidad neta potencial", "Margen neto"),
                [(p["codigo"], p["nombre"], p["stock"], moneda(p["utilidad_neta_potencial"]),
                  f'{p["margen_neto"]:.2f}%') for p in analisis["top_rentables"]],
                {"producto": 240, "utilidad": 190}, altura=10)
            crear_tabla("Productos sin existencias",
                ("codigo", "producto", "categoria", "costo", "precio"),
                ("Código", "Producto", "Categoría", "Costo", "Precio"),
                [(p["codigo"], p["nombre"], p["categoria"], moneda(p["costo_unitario"]), moneda(p["precio_venta"]))
                 for p in analisis["productos_sin_stock"]],
                {"producto": 220, "categoria": 160}, altura=5, vacio="Todos los productos tienen existencias.")
            crear_tabla("Rentabilidad por categoría",
                ("categoria", "productos", "unidades", "compra", "venta", "ganancia", "utilidad", "margen"),
                ("Categoría", "Productos", "Unidades", "Compra", "Venta potencial", "Ganancia comercial", "Utilidad neta", "Margen neto"),
                [(p["categoria"], p["productos"], p["unidades"], moneda(p["valor_compra"]),
                  moneda(p["valor_venta"]), moneda(p["ganancia_potencial"]),
                  moneda(p["utilidad_neta_potencial"]), f'{p["margen_neto"]:.2f}%') for p in analisis["categorias"]],
                {"categoria": 140}, altura=5)
            crear_tabla("Simulador de precios para alcanzar el margen neto objetivo",
                ("codigo", "producto", "actual", "margen", "sugerido", "ajuste", "estado"),
                ("Código", "Producto", "Precio actual", "Margen neto actual", "Precio sugerido", "Ajuste", "Estado"),
                [(p["codigo"], p["nombre"], moneda(p["precio_venta"]), f'{p["margen_neto"]:.2f}%',
                  moneda(p["precio_sugerido"]), moneda(p["ajuste_precio"]), p["estado"])
                 for p in analisis["productos_bajo_objetivo"]],
                {"producto": 200}, altura=8, vacio="Todos los productos alcanzan el margen neto objetivo.")
            refrescar_vista()
        except Exception as error:
            messagebox.showerror("Rentabilidad", str(error), parent=detalle)
    cargar_tablas_sin_mensaje()

    def rueda(evento):
        lienzo.yview_scroll(int(-1 * (evento.delta / 120)), "units")
    detalle.bind("<MouseWheel>", rueda)


def generar_reporte():
    try:
        if not archivo_seleccionado.exists():
            raise FileNotFoundError("Selecciona un archivo Excel válido.")

        productos = cargar_productos_con_movimientos()

        if not productos:
            raise ValueError("El Excel no contiene productos.")

        metricas = calcular_metricas(productos)
        actualizar_panel(metricas)
        actualizar_tabla_rentabilidad(metricas)
        # Sincroniza y consulta SQLite antes de generar el informe para incluir alertas vigentes.
        sincronizar_alertas(productos)
        archivo_pdf = generar_pdf(productos, metricas)

        if callable(actualizar_historial):
             actualizar_historial()

        messagebox.showinfo(
            "Reporte generado",
            f"El PDF se generó correctamente:\n\n{archivo_pdf}"
        )

        estado.config(text="Reporte generado correctamente", fg=VERDE)

    except Exception as error:
        messagebox.showerror("Error", str(error))
        estado.config(text="Error al generar el reporte", fg=ROJO)


def abrir_reportes():
    carpeta = BASE_DIR / "reports"
    carpeta.mkdir(exist_ok=True)

    import os
    os.startfile(carpeta)


# ---------------- MENÚ LATERAL ----------------

def abrir_historial():
    historial = tk.Toplevel(ventana)
    historial.title("Historial de reportes | Termicoud AutoReport")
    ajustar_ventana(historial, 940, 590, 720, 460)
    historial.configure(bg=FONDO)

    historial.transient(ventana)

    encabezado = tk.Frame(historial, bg=FONDO)
    encabezado.pack(fill="x", padx=25, pady=(20, 10))

    tk.Label(
        encabezado,
        text="Historial de reportes",
        font=("Segoe UI", 21, "bold"),
        bg=FONDO,
        fg=TEXTO
    ).pack(anchor="w")

    tk.Label(
        encabezado,
        text="Consulta y abre los reportes PDF generados.",
        font=("Segoe UI", 10),
        bg=FONDO,
        fg=GRIS
    ).pack(anchor="w", pady=(4, 0))

    # La zona de acciones se reserva antes del contenedor expandible.
    # Así los botones permanecen visibles incluso al reducir la ventana.
    botones = tk.Frame(historial, bg=FONDO)
    botones.pack(side="bottom", fill="x", padx=25, pady=(0, 20))

    contenedor = tk.Frame(
        historial, bg=BLANCO,
        highlightthickness=1, highlightbackground=BORDE
    )
    contenedor.pack(fill="both", expand=True, padx=25, pady=(8, 15))

    columnas = ("archivo", "fecha", "tamano")

    tabla = ttk.Treeview(
        contenedor,
        columns=columnas,
        show="headings",
        height=13
    )

    tabla.heading("archivo", text="Nombre del reporte")
    tabla.heading("fecha", text="Fecha de generación")
    tabla.heading("tamano", text="Tamaño")

    tabla.column("archivo", width=500)
    tabla.column("fecha", width=190, anchor="center")
    tabla.column("tamano", width=100, anchor="center")

    scroll = ttk.Scrollbar(
        contenedor,
        orient="vertical",
        command=tabla.yview
    )
    tabla.configure(yscrollcommand=scroll.set)

    tabla.pack(side="left", fill="both", expand=True, padx=(14, 0), pady=14)
    scroll.pack(side="right", fill="y", padx=(0, 14), pady=14)

    carpeta_reportes = BASE_DIR / "reports"

    def cargar_historial():
        tabla.delete(*tabla.get_children())

        carpeta_reportes.mkdir(parents=True, exist_ok=True)

        archivos = sorted(
            carpeta_reportes.glob("*.pdf"),
            key=lambda archivo: archivo.stat().st_mtime,
            reverse=True
        )

        if not archivos:
            tabla.insert(
                "",
                "end",
                values=("No hay reportes generados", "", "")
            )
            return

        for archivo in archivos:
            fecha = datetime.fromtimestamp(
                archivo.stat().st_mtime
            ).strftime("%d/%m/%Y %H:%M")

            tamano = f"{archivo.stat().st_size / 1024:.1f} KB"

            tabla.insert(
                "",
                "end",
                values=(archivo.name, fecha, tamano)
            )

    global actualizar_historial
    actualizar_historial = cargar_historial

    def cerrar_historial():
        global actualizar_historial
        actualizar_historial = None
        historial.destroy()

    historial.protocol("WM_DELETE_WINDOW", cerrar_historial)

    cargar_historial()


    def abrir_pdf():
        seleccion = tabla.selection()

        if not seleccion:
            messagebox.showwarning(
                "Selecciona un reporte",
                "Primero selecciona un PDF del historial.",
                parent=ventana
            )
            return

        valores = tabla.item(seleccion[0], "values")
        nombre_archivo = valores[0]

        if not str(nombre_archivo).lower().endswith(".pdf"):
            messagebox.showinfo(
                "Sin reportes",
                "Todavía no hay reportes PDF disponibles.",
                parent=ventana
            )
            return

        ruta_pdf = carpeta_reportes / nombre_archivo

        if not ruta_pdf.exists():
            messagebox.showerror(
                "Archivo no encontrado",
                "El reporte seleccionado ya no existe.",
                parent=ventana
            )
            cargar_historial()
            return

        try:
            os.startfile(str(ruta_pdf))
        except Exception as error:
            messagebox.showerror(
                "Error al abrir",
                f"No se pudo abrir el reporte:\n{error}",
                parent=ventana
            )

    tk.Button(
        botones,
        text="Abrir PDF seleccionado",
        command=abrir_pdf,
        bg=AZUL,
        fg="white",
        font=("Segoe UI", 10, "bold"),
        relief="flat",
        padx=15,
        pady=9,
        cursor="hand2"
    ).pack(side="left")

    tk.Button(
        botones,
        text="Actualizar historial",
        command=cargar_historial,
        bg=FONDO_SUAVE,
        fg=TEXTO,
        font=("Segoe UI", 10),
        relief="flat",
        padx=15,
        pady=9,
        cursor="hand2"
    ).pack(side="left", padx=10)

    cargar_historial()



def abrir_alertas_inteligentes():
    """Panel de alertas persistentes basadas en el Excel activo."""
    try:
        productos = cargar_productos_con_movimientos()
        resultado_inicial = sincronizar_alertas(productos)
    except Exception as error:
        messagebox.showerror("Alertas inteligentes", str(error))
        return

    panel = tk.Toplevel(ventana)
    panel.title("Alertas inteligentes | Termicoud AutoReport")
    ajustar_ventana(panel, 1180, 760, 800, 540)
    panel.configure(bg=FONDO)

    encabezado = tk.Frame(panel, bg=FONDO)
    encabezado.pack(fill="x", padx=26, pady=(22, 14))
    tk.Label(encabezado, text="CONTROL PREVENTIVO / INVENTARIO",
             font=("Segoe UI", 8, "bold"), fg=AZUL, bg=FONDO).pack(anchor="w")
    tk.Label(encabezado, text="Alertas inteligentes",
             font=("Segoe UI", 24, "bold"), fg=TEXTO, bg=FONDO).pack(anchor="w", pady=(2, 1))
    tk.Label(encabezado,
             text="Incidencias detectadas automáticamente en el inventario seleccionado.",
             font=("Segoe UI", 10), fg=GRIS, bg=FONDO).pack(anchor="w")

    resumen_frame = tk.Frame(panel, bg=FONDO)
    resumen_frame.pack(fill="x", padx=20, pady=(0, 14))

    def tarjeta_resumen(titulo, color):
        tarjeta = tk.Frame(resumen_frame, bg=BLANCO, padx=16, pady=13,
                           highlightthickness=1, highlightbackground="#DCE5F2")
        tarjeta.pack(side="left", fill="both", expand=True, padx=6)
        tk.Frame(tarjeta, bg=color, width=4).pack(side="left", fill="y", padx=(0, 11))
        bloque = tk.Frame(tarjeta, bg=BLANCO)
        bloque.pack(side="left", fill="both", expand=True)
        tk.Label(bloque, text=titulo.upper(), font=("Segoe UI", 8, "bold"),
                 fg=GRIS, bg=BLANCO).pack(anchor="w")
        valor = tk.Label(bloque, text="0", font=("Segoe UI", 21, "bold"),
                         fg=color, bg=BLANCO)
        valor.pack(anchor="w", pady=(5, 0))
        return valor

    valor_activas = tarjeta_resumen("Activas", AZUL)
    valor_criticas = tarjeta_resumen("Críticas", ROJO)
    valor_atendidas = tarjeta_resumen("Atendidas", VERDE)
    valor_resueltas = tarjeta_resumen("Resueltas (historial)", GRIS)

    contenedor = tk.Frame(panel, bg=BLANCO, padx=18, pady=15,
                          highlightthickness=1, highlightbackground="#DCE5F2")
    contenedor.pack(fill="both", expand=True, padx=26, pady=(0, 18))

    barra = tk.Frame(contenedor, bg=BLANCO)
    barra.pack(fill="x", pady=(0, 12))
    tk.Label(barra, text="Incidencias detectadas", font=("Segoe UI", 12, "bold"),
             fg=TEXTO, bg=BLANCO).pack(side="left")
    filtro = ttk.Combobox(
        barra,
        values=["Pendientes", "Todas", "Activas", "Atendidas", "Críticas",
                "Prioridad alta", "Resueltas (historial)", "Duplicadas archivadas"],
        state="readonly", width=22, font=("Segoe UI", 9)
    )
    filtro.set("Pendientes")
    filtro.pack(side="left", padx=(18, 0))

    marco_tabla = tk.Frame(contenedor, bg=BLANCO)
    marco_tabla.pack(fill="both", expand=True)
    columnas = ("codigo", "producto", "tipo", "prioridad", "stock", "minimo", "estado", "fecha")
    tabla = ttk.Treeview(marco_tabla, columns=columnas, show="headings", height=9)
    encabezados_tabla = {
        "codigo": "Código", "producto": "Producto", "tipo": "Tipo de alerta",
        "prioridad": "Prioridad", "stock": "Stock", "minimo": "Mínimo",
        "estado": "Estado", "fecha": "Detectada"
    }
    anchos = {"codigo": 105, "producto": 205, "tipo": 150, "prioridad": 90,
              "stock": 65, "minimo": 65, "estado": 95, "fecha": 135}
    for columna in columnas:
        tabla.heading(columna, text=encabezados_tabla[columna])
        tabla.column(columna, width=anchos[columna],
                     minwidth=55, anchor="center" if columna not in ("producto", "tipo") else "w",
                     stretch=True)
    scroll = ttk.Scrollbar(marco_tabla, orient="vertical", command=tabla.yview)
    tabla.configure(yscrollcommand=scroll.set)
    tabla.pack(side="left", fill="both", expand=True)
    scroll.pack(side="right", fill="y")
    tabla.tag_configure("critica", foreground=ROJO, background="#FFF5F5")
    tabla.tag_configure("alta", foreground="#B7791F", background="#FFFBEB")
    tabla.tag_configure("atendida", foreground=VERDE, background="#F0FDF4")
    tabla.tag_configure("resuelta", foreground=GRIS, background="#F7F9FC")
    tabla.tag_configure("duplicada", foreground=GRIS, background="#F2F4F7")

    detalle = tk.Label(
        contenedor, text="Selecciona una alerta para consultar su detalle y las acciones registradas.",
        font=("Segoe UI", 9), fg=GRIS, bg="#F7F9FC", anchor="w", padx=12, pady=9
    )
    detalle.pack(fill="x", pady=(10, 0))

    pie = tk.Frame(contenedor, bg=BLANCO)
    pie.pack(fill="x", side="bottom", pady=(10, 0))
    nota = tk.Label(
        pie,
        text="Pendientes = activas y atendidas. El historial conserva las alertas resueltas; los duplicados se archivan.",
        font=("Segoe UI", 8), fg=GRIS, bg=BLANCO
    )
    nota.pack(side="left")

    estado_actualizacion = tk.Label(
        pie, text="Aún no se ha actualizado manualmente.",
        font=("Segoe UI", 8), fg=GRIS, bg=BLANCO, anchor="e"
    )
    estado_actualizacion.pack(side="right", padx=(12, 0))

    def actualizar(mostrar_feedback=False):
        try:
            inventario_actual = cargar_productos_con_movimientos()
            resultado = sincronizar_alertas(inventario_actual)
            resumen = obtener_resumen()
            momento = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
            nuevas = int(resultado.get("nuevas", 0))
            resueltas = int(resultado.get("resueltas", 0))
            estado_actualizacion.config(
                text=f"Última actualización: {momento} · +{nuevas} nuevas · {resueltas} resueltas",
                fg=VERDE if (nuevas or resueltas) else GRIS
            )
            if mostrar_feedback:
                if nuevas or resueltas:
                    messagebox.showinfo(
                        "Inventario actualizado",
                        f"Actualización completada.\\n\\nNuevas alertas: {nuevas}\\nAlertas resueltas: {resueltas}",
                        parent=panel
                    )
                else:
                    messagebox.showinfo(
                        "Inventario actualizado",
                        "El Excel se leyó correctamente. No se detectaron cambios en las alertas.",
                        parent=panel
                    )
            valor_activas.config(text=str(resumen["activas"]))
            valor_criticas.config(text=str(resumen["criticas"]))
            valor_atendidas.config(text=str(resumen["atendidas"]))
            valor_resueltas.config(text=str(resumen["resueltas"]))
            tabla.delete(*tabla.get_children())
            for alerta in listar_alertas(filtro.get()):
                prioridad = alerta["prioridad"]
                estado_alerta = alerta["estado"]
                etiqueta_tipo = {
                    "agotado": "Producto agotado",
                    "stock_bajo": "Stock bajo",
                    "margen_negativo": "Margen negativo"
                }.get(alerta["tipo"], alerta["tipo"])
                fecha = alerta["creada_en"].replace("T", " ")[:16]
                tag = ("duplicada" if estado_alerta == "Duplicada" else
                       "resuelta" if estado_alerta == "Resuelta" else
                       "atendida" if estado_alerta == "Atendida" else
                       "critica" if prioridad == "Crítica" else "alta")
                tabla.insert(
                    "", "end", iid=str(alerta["id"]),
                    values=(alerta["codigo"], alerta["producto"], etiqueta_tipo,
                            prioridad, alerta["stock"], alerta["stock_minimo"],
                            estado_alerta, fecha), tags=(tag,)
                )
            return resultado
        except Exception as error:
            estado_actualizacion.config(
                text="No se pudo actualizar. Revisa el archivo Excel.",
                fg=ROJO
            )
            messagebox.showerror("Alertas inteligentes", str(error), parent=panel)
            return None

    def actualizar_manual():
        actualizar(mostrar_feedback=True)

    def seleccion_actual():
        seleccion = tabla.selection()
        if not seleccion:
            messagebox.showinfo("Alertas", "Selecciona una alerta de la tabla.", parent=panel)
            return None
        return obtener_alerta(int(seleccion[0]))

    def ver_detalle():
        alerta = seleccion_actual()
        if not alerta:
            return

        tipos = {"agotado": "Producto agotado", "stock_bajo": "Stock bajo",
                 "margen_negativo": "Margen negativo"}
        ventana_detalle = tk.Toplevel(panel)
        ventana_detalle.title("Detalle de alerta | Termicoud AutoReport")
        ventana_detalle.transient(panel)
        ventana_detalle.configure(bg=FONDO)
        ajustar_ventana(ventana_detalle, 620, 590, 460, 420)

        tk.Label(ventana_detalle, text="DETALLE / TRAZABILIDAD",
                 font=("Segoe UI", 8, "bold"), fg=AZUL, bg=FONDO
                 ).pack(anchor="w", padx=22, pady=(20, 4))
        tk.Label(ventana_detalle, text=alerta.get("producto") or "Producto",
                 font=("Segoe UI", 19, "bold"), fg=TEXTO, bg=FONDO
                 ).pack(anchor="w", padx=22)
        tk.Label(ventana_detalle,
                 text=f'{alerta.get("codigo", "—")}  ·  {tipos.get(alerta.get("tipo"), alerta.get("tipo", "—"))}',
                 font=("Segoe UI", 10), fg=GRIS, bg=FONDO
                 ).pack(anchor="w", padx=22, pady=(3, 14))

        cuerpo = tk.Frame(ventana_detalle, bg=BLANCO, padx=18, pady=16,
                          highlightthickness=1, highlightbackground="#DCE5F2")
        cuerpo.pack(fill="both", expand=True, padx=20, pady=(0, 14))

        datos = [
            ("Estado", alerta.get("estado") or "—"),
            ("Prioridad", alerta.get("prioridad") or "—"),
            ("Categoría", alerta.get("categoria") or "—"),
            ("Stock actual", str(alerta.get("stock", "—"))),
            ("Stock mínimo", str(alerta.get("stock_minimo", "—"))),
            ("Detectada", (alerta.get("creada_en") or "—").replace("T", " ")),
            ("Atendida", (alerta.get("atendida_en") or "No registrada").replace("T", " ")),
            ("Resuelta", (alerta.get("resuelta_en") or "Pendiente").replace("T", " ")),
        ]
        for indice, (etiqueta, valor) in enumerate(datos):
            fila = tk.Frame(cuerpo, bg=BLANCO)
            fila.pack(fill="x", pady=3)
            tk.Label(fila, text=etiqueta, width=16, anchor="w",
                     font=("Segoe UI", 9, "bold"), fg=GRIS, bg=BLANCO
                     ).pack(side="left")
            tk.Label(fila, text=valor, anchor="w", justify="left",
                     font=("Segoe UI", 9), fg=TEXTO, bg=BLANCO
                     ).pack(side="left", fill="x", expand=True)

        tk.Frame(cuerpo, bg="#DCE5F2", height=1).pack(fill="x", pady=12)
        tk.Label(cuerpo, text="MOTIVO / ACCIÓN REGISTRADA",
                 font=("Segoe UI", 9, "bold"), fg=AZUL, bg=BLANCO
                 ).pack(anchor="w", pady=(0, 7))
        observaciones = alerta.get("observaciones") or "Todavía no se ha registrado ningún motivo o acción."
        campo_observaciones = tk.Text(
            cuerpo, height=6, wrap="word", font=("Segoe UI", 10),
            relief="solid", bd=1, padx=10, pady=8,
            bg="#F8FAFC", fg=TEXTO
        )
        campo_observaciones.pack(fill="both", expand=True)
        campo_observaciones.insert("1.0", observaciones)
        campo_observaciones.config(state="disabled")

        tk.Button(ventana_detalle, text="Cerrar", command=ventana_detalle.destroy,
                  font=("Segoe UI", 9, "bold"), fg=BLANCO, bg=AZUL,
                  activebackground="#1D4ED8", relief="flat", padx=22, pady=9,
                  cursor="hand2", bd=0).pack(anchor="e", padx=20, pady=(0, 16))

    def actualizar_resumen_seleccion(_evento=None):
        seleccion = tabla.selection()
        if not seleccion:
            detalle.config(text="Selecciona una alerta para consultar su detalle y las acciones registradas.")
            return
        alerta = obtener_alerta(int(seleccion[0]))
        if alerta:
            detalle.config(
                text=f'{alerta.get("codigo", "—")} · {alerta.get("producto", "—")} | '
                     f'Estado: {alerta.get("estado", "—")} | '
                     f'Motivo/acción: {"Registrado" if alerta.get("observaciones") else "Sin registrar"}. '
                     f'Pulsa «Ver detalle» para consultar toda la información.'
            )

    def registrar_atencion():
        alerta = seleccion_actual()
        if not alerta:
            return
        if alerta["estado"] != "Activa":
            messagebox.showinfo(
                "Registro de atención",
                "Solo puedes registrar la atención de una alerta que esté Activa.",
                parent=panel
            )
            return

        dialogo = tk.Toplevel(panel)
        dialogo.title("Registrar acción realizada")
        dialogo.transient(panel)
        dialogo.grab_set()
        dialogo.configure(bg=FONDO)
        ajustar_ventana(dialogo, 540, 430, 420, 300)

        tk.Label(dialogo, text="REGISTRO DE ATENCIÓN", font=("Segoe UI", 8, "bold"),
                 fg=AZUL, bg=FONDO).pack(anchor="w", padx=20, pady=(18, 4))
        tk.Label(dialogo, text=f'{alerta["codigo"]} · {alerta["producto"]}',
                 font=("Segoe UI", 15, "bold"), fg=TEXTO, bg=FONDO).pack(anchor="w", padx=20)
        tk.Label(dialogo, text="Describe qué acción se realizó para atender esta incidencia:",
                 font=("Segoe UI", 9), fg=GRIS, bg=FONDO).pack(anchor="w", padx=20, pady=(12, 6))
        campo = tk.Text(dialogo, height=6, wrap="word", font=("Segoe UI", 10),
                        relief="solid", bd=1, padx=9, pady=8)
        campo.pack(fill="both", expand=True, padx=20)
        campo.focus_set()

        def guardar():
            observacion = campo.get("1.0", "end").strip()
            if not observacion:
                messagebox.showwarning(
                    "Falta la observación",
                    "Escribe la acción realizada antes de confirmar.",
                    parent=dialogo
                )
                return
            if marcar_atendida(alerta["id"], observacion):
                dialogo.destroy()
                actualizar()
                messagebox.showinfo(
                    "Atención registrada",
                    "La alerta quedó marcada como Atendida y la acción se guardó en SQLite.",
                    parent=panel
                )
            else:
                messagebox.showwarning(
                    "No se pudo actualizar",
                    "La alerta ya no está activa. Actualiza la lista.",
                    parent=dialogo
                )

        botones = tk.Frame(dialogo, bg=FONDO)
        botones.pack(fill="x", padx=20, pady=14)
        tk.Button(botones, text="Cancelar", command=dialogo.destroy,
                  font=("Segoe UI", 9), fg=AZUL, bg="#EAF1FF",
                  relief="flat", padx=15, pady=8, cursor="hand2").pack(side="right")
        tk.Button(botones, text="Guardar y marcar atendida", command=guardar,
                  font=("Segoe UI", 9, "bold"), fg=BLANCO, bg=AZUL,
                  relief="flat", padx=15, pady=8, cursor="hand2").pack(side="right", padx=(0, 8))

    def abrir_configuracion_alertas():
        config = obtener_configuracion()
        dialogo_config = tk.Toplevel(panel)
        dialogo_config.title("Configuración de inteligencia")
        dialogo_config.transient(panel)
        dialogo_config.grab_set()
        ajustar_ventana(dialogo_config, 480, 520, 420, 380)
        dialogo_config.configure(bg=FONDO)
        tk.Label(dialogo_config, text="CONFIGURACIÓN DE ALERTAS",
                 font=("Segoe UI", 9, "bold"), fg=AZUL, bg=FONDO).pack(anchor="w", padx=22, pady=(20, 5))
        tk.Label(dialogo_config, text="Activa las reglas y ajusta el horizonte del pronóstico.",
                 font=("Segoe UI", 10), fg=GRIS, bg=FONDO).pack(anchor="w", padx=22, pady=(0, 14))
        cuerpo_config = tk.Frame(dialogo_config, bg=BLANCO, padx=18, pady=16)
        cuerpo_config.pack(fill="both", expand=True, padx=20)
        variables = {}
        for clave, texto in [
            ("alerta_agotado", "Alertar cuando un producto esté agotado"),
            ("alerta_stock_bajo", "Alertar cuando alcance el stock mínimo"),
            ("alerta_margen_negativo", "Alertar cuando la venta sea inferior al costo")
        ]:
            variables[clave] = tk.BooleanVar(value=config[clave])
            tk.Checkbutton(cuerpo_config, text=texto, variable=variables[clave],
                           bg=BLANCO, fg=TEXTO, activebackground=BLANCO,
                           font=("Segoe UI", 9), anchor="w").pack(fill="x", pady=5)
        tk.Frame(cuerpo_config, bg=BORDE, height=1).pack(fill="x", pady=12)
        tk.Label(cuerpo_config, text="Días para analizar movimientos", bg=BLANCO,
                 fg=GRIS, font=("Segoe UI", 9, "bold")).pack(anchor="w")
        dias_analisis = tk.Spinbox(cuerpo_config, from_=1, to=365, width=8)
        dias_analisis.delete(0, "end")
        dias_analisis.insert(0, str(config["dias_analisis"]))
        dias_analisis.pack(anchor="w", pady=(4, 10))
        tk.Label(cuerpo_config, text="Días de cobertura objetivo", bg=BLANCO,
                 fg=GRIS, font=("Segoe UI", 9, "bold")).pack(anchor="w")
        dias_cobertura = tk.Spinbox(cuerpo_config, from_=1, to=365, width=8)
        dias_cobertura.delete(0, "end")
        dias_cobertura.insert(0, str(config["dias_cobertura"]))
        dias_cobertura.pack(anchor="w", pady=(4, 0))

        def guardar_config():
            nuevo = {clave: variable.get() for clave, variable in variables.items()}
            try:
                nuevo["dias_analisis"] = int(dias_analisis.get())
                nuevo["dias_cobertura"] = int(dias_cobertura.get())
                guardar_configuracion(nuevo)
            except ValueError as error:
                messagebox.showwarning("Configuración inválida", str(error), parent=dialogo_config)
                return
            dialogo_config.destroy()
            actualizar()
            messagebox.showinfo("Configuración guardada",
                                "Las reglas y parámetros quedaron guardados localmente.",
                                parent=panel)

        tk.Button(dialogo_config, text="Guardar configuración", command=guardar_config,
                  font=("Segoe UI", 9, "bold"), fg=BLANCO, bg=AZUL,
                  relief="flat", padx=16, pady=9).pack(anchor="e", padx=20, pady=14)

    def obtener_predicciones_actuales():
        inventario_actual = cargar_productos_con_movimientos()
        origen = str(archivo_seleccionado.resolve())
        movimientos_actuales = listar_movimientos(origen, "Salida", 100000)
        return calcular_predicciones(inventario_actual, origen, movimientos_actuales)

    def abrir_pronostico():
        try:
            predicciones = obtener_predicciones_actuales()
        except Exception as error:
            messagebox.showerror("Pronóstico de inventario", str(error), parent=panel)
            return
        ventana_pronostico = tk.Toplevel(panel)
        ventana_pronostico.title("Pronóstico de agotamiento | Termicoud")
        ajustar_ventana(ventana_pronostico, 980, 600, 720, 460)
        ventana_pronostico.configure(bg=FONDO)
        tk.Label(ventana_pronostico, text="PRONÓSTICO DE CONSUMO Y REPOSICIÓN",
                 font=("Segoe UI", 9, "bold"), fg=AZUL, bg=FONDO).pack(anchor="w", padx=20, pady=(18, 4))
        tk.Label(ventana_pronostico,
                 text="Estimación basada en las salidas registradas en el período configurado. No es una garantía de demanda futura.",
                 font=("Segoe UI", 9), fg=GRIS, bg=FONDO).pack(anchor="w", padx=20, pady=(0, 12))
        marco_pred = tk.Frame(ventana_pronostico, bg=BLANCO, padx=12, pady=12)
        marco_pred.pack(fill="both", expand=True, padx=18, pady=(0, 18))
        cols = ("codigo", "producto", "stock", "salidas", "promedio", "dias", "reposicion", "estado")
        tabla_pred = ttk.Treeview(marco_pred, columns=cols, show="headings")
        titulos_pred = ("Código", "Producto", "Stock", "Salidas", "Consumo/día", "Días estimados", "Reposición", "Estado")
        anchos_pred = (95, 190, 65, 70, 95, 100, 95, 145)
        for col, titulo, ancho in zip(cols, titulos_pred, anchos_pred):
            tabla_pred.heading(col, text=titulo)
            tabla_pred.column(col, width=ancho, minwidth=55, anchor="center")
        scroll_pred = ttk.Scrollbar(marco_pred, orient="vertical", command=tabla_pred.yview)
        tabla_pred.configure(yscrollcommand=scroll_pred.set)
        tabla_pred.pack(side="left", fill="both", expand=True)
        scroll_pred.pack(side="right", fill="y")
        for item in predicciones:
            dias = f'{item["dias_restantes"]:.1f}' if item["dias_restantes"] is not None else "Sin datos"
            tabla_pred.insert("", "end", values=(item["codigo"], item["producto"], item["stock"],
                item["salidas_periodo"], item["consumo_diario"], dias,
                item["reposicion_sugerida"], item["estado"]))
        if not predicciones:
            tabla_pred.insert("", "end", values=("", "No hay productos para analizar", "", "", "", "", "", ""))

    def exportar_inteligencia(formato):
        try:
            alertas_actuales = listar_alertas("Todas")
            predicciones = obtener_predicciones_actuales()
            if formato == "xlsx":
                destino = filedialog.asksaveasfilename(
                    parent=panel, title="Exportar inteligencia de inventario",
                    defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")],
                    initialfile="reporte_inteligencia.xlsx")
                if not destino:
                    return
                archivo = exportar_reporte_inteligencia(alertas_actuales, predicciones, destino)
            else:
                destino = filedialog.asksaveasfilename(
                    parent=panel, title="Exportar inteligencia de inventario",
                    defaultextension=".pdf", filetypes=[("PDF", "*.pdf")],
                    initialfile="reporte_inteligencia.pdf")
                if not destino:
                    return
                archivo = exportar_reporte_inteligencia_pdf(alertas_actuales, predicciones, destino)
            messagebox.showinfo("Reporte generado", f"El reporte se guardó correctamente:\\n{archivo}", parent=panel)
        except Exception as error:
            messagebox.showerror("Error al exportar", str(error), parent=panel)

    tk.Button(barra, text="Configurar", command=abrir_configuracion_alertas,
              font=("Segoe UI", 8, "bold"), fg=AZUL, bg="#EAF1FF",
              relief="flat", padx=9, pady=9, cursor="hand2").pack(side="right", padx=(5, 0))
    tk.Button(barra, text="Pronóstico", command=abrir_pronostico,
              font=("Segoe UI", 8, "bold"), fg=AZUL, bg="#EAF1FF",
              relief="flat", padx=9, pady=9, cursor="hand2").pack(side="right", padx=(5, 0))
    tk.Button(barra, text="Reporte Excel", command=lambda: exportar_inteligencia("xlsx"),
              font=("Segoe UI", 8, "bold"), fg=AZUL, bg="#EAF1FF",
              relief="flat", padx=9, pady=9, cursor="hand2").pack(side="right", padx=(5, 0))
    tk.Button(barra, text="Reporte PDF", command=lambda: exportar_inteligencia("pdf"),
              font=("Segoe UI", 8, "bold"), fg=AZUL, bg="#EAF1FF",
              relief="flat", padx=9, pady=9, cursor="hand2").pack(side="right", padx=(5, 0))

    tk.Button(
        barra, text="Registrar atención", command=registrar_atencion,
        font=("Segoe UI", 9, "bold"), fg=BLANCO, bg=AZUL,
        activebackground="#1D4ED8", relief="flat", padx=14, pady=9,
        cursor="hand2", bd=0
    ).pack(side="right", padx=(6, 0))
    tk.Button(
        barra, text="Ver detalle", command=ver_detalle,
        font=("Segoe UI", 9, "bold"), fg=AZUL, bg="#EAF1FF",
        activebackground="#DCE8FF", relief="flat", padx=14, pady=9,
        cursor="hand2", bd=0
    ).pack(side="right", padx=(6, 0))
    tk.Button(
        barra, text="Actualizar alertas", command=actualizar_manual,
        font=("Segoe UI", 9, "bold"), fg=AZUL, bg="#EAF1FF",
        activebackground="#DCE8FF", relief="flat", padx=14, pady=9,
        cursor="hand2", bd=0
    ).pack(side="right", padx=(6, 0))

    tabla.bind("<<TreeviewSelect>>", actualizar_resumen_seleccion)
    filtro.bind("<<ComboboxSelected>>", lambda _e: actualizar())


    actualizar()


def abrir_inventario():
    from openpyxl import load_workbook

    ventana_inv = tk.Toplevel(ventana)
    ventana_inv.title("Termicoud | Inventario")
    ajustar_ventana(ventana_inv, 1240, 780, 820, 540)
    ventana_inv.configure(bg=FONDO)

    # Cargar Excel con normalización de encabezados
    try:
        productos = cargar_productos_con_movimientos()
    except Exception as error:
        ventana_inv.destroy()
        messagebox.showerror("Error de inventario", str(error))
        return

    # Funciones auxiliares
    def numero(valor):
        return float(valor or 0)

    def obtener_estado(producto):
        stock = numero(producto["stock"])
        minimo = numero(producto["min_stock"])

        if stock == 0:
            return "Agotado"
        elif stock <= minimo:
            return "Stock bajo"
        return "Disponible"

    # Encabezado
    tk.Label(
        ventana_inv,
        text="GESTIÓN DE PRODUCTOS",
        font=("Segoe UI", 8, "bold"),
        fg=AZUL,
        bg=FONDO
    ).pack(anchor="w", padx=25, pady=(20, 2))

    tk.Label(
        ventana_inv,
        text="Inventario de productos",
        font=("Segoe UI", 25, "bold"),
        fg=TEXTO,
        bg=FONDO
    ).pack(anchor="w", padx=25, pady=(0, 3))

    tk.Label(
        ventana_inv,
        text="Consulta, busca y controla el estado de tus productos.",
        font=("Segoe UI", 10),
        fg=GRIS,
        bg=FONDO
    ).pack(anchor="w", padx=25, pady=(0, 18))

    # Indicadores
    marco_indicadores = tk.Frame(ventana_inv, bg=FONDO)
    marco_indicadores.pack(fill="x", padx=25, pady=(0, 18))

    def crear_indicador(titulo, color):
        tarjeta = tk.Frame(
            marco_indicadores, bg=BLANCO, padx=17, pady=15,
            highlightthickness=1, highlightbackground="#DCE5F2"
        )
        tarjeta.pack(side="left", fill="both", expand=True, padx=(0, 10), pady=3)
        tk.Frame(tarjeta, bg=color, width=4).pack(side="left", fill="y", padx=(0, 12))
        bloque = tk.Frame(tarjeta, bg=BLANCO)
        bloque.pack(side="left", fill="both", expand=True)
        tk.Label(
            bloque, text=titulo.upper(), font=("Segoe UI", 8, "bold"),
            fg=GRIS, bg=BLANCO
        ).pack(anchor="w")
        valor = tk.Label(
            bloque, text="0", font=("Segoe UI", 23, "bold"),
            fg=color, bg=BLANCO
        )
        valor.pack(anchor="w", pady=(7, 0))
        return valor

    indicador_total = crear_indicador("Total productos", AZUL)
    indicador_disponibles = crear_indicador("Disponibles", VERDE)
    indicador_bajos = crear_indicador("Stock bajo", "#E69B20")
    indicador_agotados = crear_indicador("Agotados", ROJO)

    # Estadísticas generales
    total = len(productos)
    disponibles = sum(
        1 for p in productos if obtener_estado(p) == "Disponible"
    )
    bajos = sum(
        1 for p in productos if obtener_estado(p) == "Stock bajo"
    )
    agotados = sum(
        1 for p in productos if obtener_estado(p) == "Agotado"
    )

    indicador_total.config(text=f"{total:,}")
    indicador_disponibles.config(text=f"{disponibles:,}")
    indicador_bajos.config(text=f"{bajos:,}")
    indicador_agotados.config(text=f"{agotados:,}")

    # Panel de filtros
    filtros = tk.Frame(ventana_inv, bg=BLANCO, padx=18, pady=13, highlightthickness=1, highlightbackground=BORDE)
    filtros.pack(fill="x", padx=25, pady=(0, 15))

    tk.Label(
        filtros,
        text="BUSCAR Y FILTRAR",
        font=("Segoe UI", 8, "bold"),
        bg=BLANCO,
        fg=GRIS
    ).grid(row=0, column=0, columnspan=7, sticky="w", pady=(0, 10))

    tk.Label(
        filtros,
        text="Buscar:",
        font=("Segoe UI", 10, "bold"),
        bg=BLANCO,
        fg=TEXTO
    ).grid(row=1, column=0, padx=(0, 8), sticky="w")

    busqueda = tk.Entry(
        filtros,
        font=("Segoe UI", 10),
        relief="solid",
        bd=1,
        width=25
    )
    busqueda.grid(row=1, column=1, padx=(0, 20), ipady=5, sticky="ew")

    tk.Label(
        filtros,
        text="Categoría:",
        font=("Segoe UI", 10, "bold"),
        bg=BLANCO,
        fg=TEXTO
    ).grid(row=1, column=2, padx=(0, 8), sticky="w")

    categorias = sorted({
        str(p["categoria"])
        for p in productos
        if p.get("categoria") is not None
    })

    filtro_categoria = ttk.Combobox(
        filtros,
        values=["Todas"] + categorias,
        state="readonly",
        width=18,
        font=("Segoe UI", 10)
    )
    filtro_categoria.set("Todas")
    filtro_categoria.grid(row=1, column=3, padx=(0, 20), sticky="ew")

    tk.Label(
        filtros,
        text="Estado:",
        font=("Segoe UI", 10, "bold"),
        bg=BLANCO,
        fg=TEXTO
    ).grid(row=1, column=4, padx=(0, 8), sticky="w")

    filtro_estado = ttk.Combobox(
        filtros,
        values=["Todos", "Disponible", "Stock bajo", "Agotado"],
        state="readonly",
        width=15,
        font=("Segoe UI", 10)
    )
    filtro_estado.set("Todos")
    filtro_estado.grid(row=1, column=5, sticky="ew")

    # Tabla de productos
    marco_tabla = tk.Frame(ventana_inv, bg=BLANCO, highlightthickness=1, highlightbackground=BORDE)
    marco_tabla.pack(fill="both", expand=True, padx=25, pady=(0, 10))

    columnas = (
        "codigo", "nombre", "categoria",
        "compra", "venta", "stock", "minimo", "estado"
    )

    tabla = ttk.Treeview(
        marco_tabla,
        columns=columnas,
        show="headings",
        style="Inventario.Treeview"
    )

    configuracion = {
        "codigo": ("Código", 105),
        "nombre": ("Producto", 190),
        "categoria": ("Categoría", 125),
        "compra": ("Compra", 90),
        "venta": ("Venta", 90),
        "stock": ("Stock", 65),
        "minimo": ("Mínimo", 65),
        "estado": ("Estado", 105)
    }

    for columna, (titulo, ancho) in configuracion.items():
        tabla.heading(columna, text=titulo)
        tabla.column(columna, width=ancho, minwidth=70, anchor="center", stretch=True)

    scroll_y = ttk.Scrollbar(
        marco_tabla,
        orient="vertical",
        command=tabla.yview
    )

    tabla.configure(yscrollcommand=scroll_y.set)

    tabla.grid(row=0, column=0, sticky="nsew")
    scroll_y.grid(row=0, column=1, sticky="ns")

    marco_tabla.grid_rowconfigure(0, weight=1)
    marco_tabla.grid_columnconfigure(0, weight=1)

    tabla.tag_configure("bajo", foreground="#A16207", background="#FFFAEB")
    tabla.tag_configure("agotado", foreground=ROJO, background="#FEF3F2")
    tabla.tag_configure("disponible", foreground=VERDE, background=BLANCO)
    tabla.tag_configure("disponible_alt", foreground=VERDE, background="#F4F7FC")

    # Resultados y filtros
    etiqueta_resultados = tk.Label(
        ventana_inv,
        text="",
        font=("Segoe UI", 9, "bold"),
        fg=GRIS,
        bg=FONDO
    )
    etiqueta_resultados.pack(anchor="w", padx=25, pady=(0, 15))

    def mostrar_productos():
        termino = busqueda.get().strip().lower()
        categoria = filtro_categoria.get()
        estado_filtro = filtro_estado.get()

        filtrados = []

        for p in productos:
            estado_producto = obtener_estado(p)

            coincide_busqueda = (
                termino in str(p["codigo"]).lower()
                or termino in str(p["nombre"]).lower()
                or termino in str(p["categoria"]).lower()
            )

            coincide_categoria = (
                categoria == "Todas"
                or str(p["categoria"]) == categoria
            )

            coincide_estado = (
                estado_filtro == "Todos"
                or estado_producto == estado_filtro
            )

            if coincide_busqueda and coincide_categoria and coincide_estado:
                filtrados.append(p)

        tabla.delete(*tabla.get_children())

        for p in filtrados:
            estado_producto = obtener_estado(p)

            valores = (
                p["codigo"],
                p["nombre"],
                p["categoria"],
                f'${numero(p["precio_compra"]):.2f}',
                f'${numero(p["precio_venta"]):.2f}',
                int(numero(p["stock"])),
                int(numero(p["min_stock"])),
                estado_producto
            )

            if estado_producto == "Agotado":
                etiqueta = "agotado"
            elif estado_producto == "Stock bajo":
                etiqueta = "bajo"
            else:
                # Alternar un fondo sutil facilita seguir cada fila.
                etiqueta = "disponible_alt" if len(tabla.get_children()) % 2 else "disponible"

            tabla.insert(
                "",
                "end",
                values=valores,
                tags=(etiqueta,)
            )

        etiqueta_resultados.config(
            text=f"Mostrando {len(filtrados)} de {len(productos)} productos"
        )

    def limpiar_filtros():
        busqueda.delete(0, tk.END)
        filtro_categoria.set("Todas")
        filtro_estado.set("Todos")
        mostrar_productos()

    busqueda.bind("<KeyRelease>", lambda evento: mostrar_productos())
    filtro_categoria.bind("<<ComboboxSelected>>", lambda evento: mostrar_productos())
    filtro_estado.bind("<<ComboboxSelected>>", lambda evento: mostrar_productos())

    btn_limpiar = tk.Button(
        filtros,
        text="Limpiar",
        command=limpiar_filtros,
        font=("Segoe UI", 9, "bold"),
        fg=AZUL,
        bg="#EAF1FF",
        relief="flat",
        padx=12,
        pady=7,
        cursor="hand2"
    )
    btn_limpiar.grid(row=1, column=6, padx=(15, 0))

    mostrar_productos()


sidebar = tk.Frame(ventana, bg=AZUL_OSCURO, width=264)
sidebar.pack(side="left", fill="y")
sidebar.pack_propagate(False)

logo = tk.Label(
    sidebar,
    text="◆  TERMICOUD",
    font=("Segoe UI", 17, "bold"),
    fg=BLANCO,
    bg=AZUL_OSCURO
)
logo.pack(anchor="w", padx=22, pady=(34, 5))

subtitulo = tk.Label(
    sidebar,
    text="AUTOREPORT",
    font=("Segoe UI", 9, "bold"),
    fg="#7FAEFF",
    bg=AZUL_OSCURO
)
subtitulo.pack(anchor="w", padx=25, pady=(0, 34))


botones_navegacion = []

def activar_menu(seleccionado):
    for boton in botones_navegacion:
        activo = boton is seleccionado
        boton.configure(
            bg="#1D3558" if activo else AZUL_OSCURO,
            fg=BLANCO if activo else "#C8D4E5",
            highlightthickness=2 if activo else 0,
            highlightbackground=AZUL
        )

def boton_menu(texto, comando):
    boton = tk.Button(
        sidebar,
        text=texto,
        command=lambda: (activar_menu(boton), comando()),

        font=("Segoe UI", 10, "bold"),
        fg="#C8D4E5",
        bg=AZUL_OSCURO,
        activebackground="#1D3558",
        activeforeground=BLANCO,
        relief="flat",
        bd=0,
        anchor="w",
        padx=20,
        pady=14,
        cursor="hand2",
        highlightthickness=0
    )
    boton.pack(fill="x", padx=12, pady=3)
    botones_navegacion.append(boton)
    boton.bind("<Enter>", lambda _e: boton.configure(
        bg="#263D5F" if boton.cget("bg") != "#1D3558" else "#1D3558",
        fg=BLANCO
    ))
    boton.bind("<Leave>", lambda _e: activar_menu(
        next((b for b in botones_navegacion if b.cget("bg") == "#1D3558"), None)
    ))
    return boton


boton_menu("▦   Panel general", cargar_datos)
boton_menu("▣   Inventario", abrir_inventario)
boton_menu("＋   Gestión de productos", lambda: abrir_gestion_productos(
    ventana, archivo_seleccionado, cargar_productos_con_movimientos, cargar_datos,
    {"azul": AZUL, "fondo": FONDO, "blanco": BLANCO, "texto": TEXTO,
     "gris": GRIS, "verde": VERDE, "rojo": ROJO, "borde": BORDE}
))
boton_menu("⚠   Alertas inteligentes", abrir_alertas_inteligentes)
boton_menu("⇄   Movimientos", abrir_movimientos_inventario)
boton_menu("＋   Seleccionar Excel", seleccionar_excel)
boton_menu("▧   Historial de reportes", abrir_historial)
activar_menu(botones_navegacion[0])

separador = tk.Frame(sidebar, bg="#34445C", height=1)
separador.pack(fill="x", padx=20, pady=25)

version = tk.Label(
    sidebar,
    text="TERMICOUD AUTOREPORT\nVersión 1.0.0",
    font=("Segoe UI", 9),
    fg="#8495AE",
    bg=AZUL_OSCURO,
    justify="left"
)
version.pack(side="bottom", anchor="w", padx=22, pady=25)


# ---------------- CONTENIDO PRINCIPAL ----------------

# ---------------- AREA DE CONTENIDO DESPLAZABLE ----------------

area_contenido = tk.Frame(ventana, bg=FONDO)
area_contenido.pack(side="left", fill="both", expand=True)

canvas_contenido = tk.Canvas(
    area_contenido,
    bg=FONDO,
    highlightthickness=0
)

scrollbar_contenido = ttk.Scrollbar(
    area_contenido,
    orient="vertical",
    command=canvas_contenido.yview
)

canvas_contenido.configure(
    yscrollcommand=scrollbar_contenido.set
)

scrollbar_contenido.pack(side="right", fill="y")
canvas_contenido.pack(side="left", fill="both", expand=True)

contenido = tk.Frame(canvas_contenido, bg=FONDO)

ventana_contenido = canvas_contenido.create_window(
    (38, 30),
    window=contenido,
    anchor="nw"
)

def actualizar_scrollregion(event=None):
    canvas_contenido.configure(
        scrollregion=canvas_contenido.bbox("all")
    )

def ajustar_ancho_contenido(event):
    canvas_contenido.itemconfigure(
        ventana_contenido,
        width=max(event.width - 76, 1)
    )

contenido.bind(
    "<Configure>",
    actualizar_scrollregion
)

canvas_contenido.bind(
    "<Configure>",
    ajustar_ancho_contenido
)

def _rueda_principal(event):
    canvas_contenido.yview_scroll(int(-1 * (event.delta / 120)), "units")

canvas_contenido.bind_all("<MouseWheel>", _rueda_principal)

tk.Label(
    contenido,
    text="VISTA GENERAL  /  INVENTARIO",
    font=("Segoe UI", 8, "bold"),
    fg=AZUL,
    bg=FONDO
).pack(anchor="w", pady=(0, 5))

encabezado = tk.Label(
    contenido,
    text="Panel general",
    font=("Segoe UI", 25, "bold"),
    fg=TEXTO,
    bg=FONDO
)
encabezado.pack(anchor="w")

descripcion = tk.Label(
    contenido,
    text="Control y análisis automatizado de inventario",
    font=("Segoe UI", 11),
    fg=GRIS,
    bg=FONDO
)
descripcion.pack(anchor="w", pady=(3, 12))


# ---------------- ARCHIVO SELECCIONADO ----------------

marco_archivo = tk.Frame(contenido, bg=BLANCO, padx=20, pady=16,
                         highlightthickness=1, highlightbackground="#DCE5F2")
marco_archivo.pack(fill="x", pady=(0, 20))

tk.Label(
    marco_archivo,
    text="ARCHIVO DE INVENTARIO",
    font=("Segoe UI", 9, "bold"),
    fg=GRIS,
    bg=BLANCO
).pack(anchor="w")

etiqueta_archivo = tk.Label(
    marco_archivo,
    text=archivo_seleccionado.name,
    font=("Segoe UI", 11, "bold"),
    fg=VERDE,
    bg=BLANCO
)
etiqueta_archivo.pack(anchor="w", pady=(5, 0))


# ---------------- TARJETAS DE ESTADÍSTICAS ----------------


marco_tarjetas = tk.Frame(contenido, bg=FONDO)
marco_tarjetas.pack(fill="x", pady=(0, 20))

def crear_tarjeta(parent, titulo, valor, color, fila, columna):
    tarjeta = tk.Frame(
        parent, bg=BLANCO, padx=18, pady=16,
        highlightthickness=1, highlightbackground="#DCE5F2"
    )
    tarjeta.grid(row=fila, column=columna, sticky="nsew", padx=7, pady=7, ipady=3)
    tk.Frame(tarjeta, bg=color, width=4).pack(side="left", fill="y", padx=(0, 13))
    contenido_tarjeta = tk.Frame(tarjeta, bg=BLANCO)
    contenido_tarjeta.pack(side="left", fill="both", expand=True)
    tk.Label(
        contenido_tarjeta, text=titulo.upper(), font=("Segoe UI", 8, "bold"),
        fg="#667085", bg=BLANCO
    ).pack(anchor="w")
    numero = tk.Label(
        contenido_tarjeta, text=valor, font=("Segoe UI", 23, "bold"),
        fg=color, bg=BLANCO
    )
    numero.pack(anchor="w", pady=(8, 0))
    return numero

# Distribución uniforme de las columnas
for columna in range(3):
    marco_tarjetas.columnconfigure(columna, weight=1)

tarjeta_productos = crear_tarjeta(
    marco_tarjetas, "Productos", "0", AZUL, 0, 0
)

tarjeta_unidades = crear_tarjeta(
    marco_tarjetas, "Unidades", "0", TEXTO, 0, 1
)

tarjeta_valor = crear_tarjeta(
    marco_tarjetas, "Valor de compra", "$0.00", VERDE, 0, 2
)

tarjeta_alertas = crear_tarjeta(
    marco_tarjetas, "Stock bajo", "0", ROJO, 1, 0
)

tarjeta_venta = crear_tarjeta(
    marco_tarjetas, "Venta potencial", "$0.00", AZUL, 1, 1
)

tarjeta_ganancia = crear_tarjeta(
    marco_tarjetas, "Ganancia potencial", "$0.00", VERDE, 1, 2
)



# ---------------- TOP 10 PRODUCTOS RENTABLES ----------------

panel_rentabilidad = tk.Frame(
    contenido,
    bg=BLANCO,
    padx=22,
    pady=18,
    highlightthickness=1,
    highlightbackground="#DCE5F2"
)
panel_rentabilidad.pack(fill="x", pady=(0, 10))

tk.Label(
    panel_rentabilidad,
    text="Top 10 productos más rentables",
    font=("Segoe UI", 16, "bold"),
    fg=TEXTO,
    bg=BLANCO
).pack(anchor="w")

tk.Label(
    panel_rentabilidad,
    text="Productos con mayor ganancia potencial según sus existencias.",
    font=("Segoe UI", 10),
    fg=GRIS,
    bg=BLANCO
).pack(anchor="w", pady=(4, 9))

tabla_rentabilidad = ttk.Treeview(
    panel_rentabilidad,
    columns=("codigo", "nombre", "stock", "ganancia"),
    show="headings",
    height=10
)

tabla_rentabilidad.heading("codigo", text="Código")
tabla_rentabilidad.heading("nombre", text="Producto")
tabla_rentabilidad.heading("stock", text="Existencias")
tabla_rentabilidad.heading("ganancia", text="Ganancia potencial")

tabla_rentabilidad.column("codigo", width=110, anchor="center")
tabla_rentabilidad.column("nombre", width=300)
tabla_rentabilidad.column("stock", width=110, anchor="center")
tabla_rentabilidad.column("ganancia", width=160, anchor="e")

tabla_rentabilidad.pack(fill="x")
tabla_rentabilidad.tag_configure("fila_par", background="#F7F9FC")
tabla_rentabilidad.tag_configure("fila_impar", background=BLANCO)

boton_rentabilidad_detallada = tk.Button(
    panel_rentabilidad,
    text="Ver análisis completo de rentabilidad",
    command=abrir_rentabilidad_detallada,
    font=("Segoe UI", 9, "bold"),
    fg=AZUL, bg="#EAF1FF", activebackground="#D8E6FF",
    relief="flat", padx=15, pady=9, cursor="hand2", bd=0
)
boton_rentabilidad_detallada.pack(anchor="e", pady=(10, 0))


# ---------------- ESTADO ----------------

estado = tk.Label(
    contenido,
    text="Preparando panel...",
    font=("Segoe UI", 10),
    fg=GRIS,
    bg=FONDO
)
estado.pack(anchor="w", pady=4)


# ---------------- ACCIONES PRINCIPALES ----------------

marco_acciones = tk.Frame(contenido, bg=FONDO)
marco_acciones.pack(fill="x", pady=(4, 12))

boton_generar_reporte = tk.Button(
    marco_acciones,
    text="▧  Generar reporte PDF",
    command=generar_reporte,
    font=("Segoe UI", 11, "bold"),
    fg=BLANCO,
    bg=AZUL,
    activebackground="#0F55D9",
    activeforeground=BLANCO,
    relief="flat",
    padx=22,
    pady=12,
    cursor="hand2",
    bd=0
)
boton_generar_reporte.pack(side="left")

boton_abrir_reportes = tk.Button(
    marco_acciones,
    text="Abrir carpeta de reportes",
    command=abrir_reportes,
    font=("Segoe UI", 10, "bold"),
    fg=AZUL,
    bg="#EAF1FF",
    activebackground="#D8E6FF",
    relief="flat",
    padx=18,
    pady=12,
    cursor="hand2",
    bd=0
)
boton_abrir_reportes.pack(side="left", padx=(12, 0))


# ---------------- INICIO ----------------

cargar_datos()

ventana.mainloop()
