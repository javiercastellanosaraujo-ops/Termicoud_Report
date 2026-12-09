import os
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
from datetime import datetime

from main import cargar_inventario, calcular_metricas, generar_pdf


# ---------------- CONFIGURACIÓN ----------------

BASE_DIR = Path(__file__).resolve().parent.parent

AZUL = "#1769FF"
AZUL_OSCURO = "#101827"
PANEL = "#17243A"
FONDO = "#F3F6FC"
BLANCO = "#FFFFFF"
TEXTO = "#172033"
GRIS = "#8491A5"
ROJO = "#E5484D"
VERDE = "#16A36A"

archivo_seleccionado = BASE_DIR / "data" / "inventario.xlsx"
actualizar_historial = None


# ---------------- VENTANA PRINCIPAL ----------------

ventana = tk.Tk()
ventana.title("Termicoud AutoReport")
ventana.geometry("1100x700")
ventana.minsize(950, 620)
ventana.configure(bg=FONDO)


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

        from openpyxl import load_workbook

        libro = load_workbook(archivo_seleccionado, data_only=True)
        hoja = libro.active

        encabezados = [celda.value for celda in hoja[1]]

        productos = []

        for fila in hoja.iter_rows(min_row=2, values_only=True):
            registro = dict(zip(encabezados, fila))

            if registro.get("codigo"):
                productos.append(registro)

        libro.close()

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

    for producto in metricas["productos_mas_rentables"]:
        tabla_rentabilidad.insert(
            "",
            "end",
            values=(
                producto["codigo"],
                producto["nombre"],
                producto["stock"],
                f'${producto["ganancia"]:,.2f}'
            )
        )


def generar_reporte():
    try:
        if not archivo_seleccionado.exists():
            raise FileNotFoundError("Selecciona un archivo Excel válido.")

        from openpyxl import load_workbook

        libro = load_workbook(archivo_seleccionado, data_only=True)
        hoja = libro.active
        encabezados = [celda.value for celda in hoja[1]]

        productos = []

        for fila in hoja.iter_rows(min_row=2, values_only=True):
            registro = dict(zip(encabezados, fila))

            if registro.get("codigo"):
                productos.append(registro)

        libro.close()

        if not productos:
            raise ValueError("El Excel no contiene productos.")

        metricas = calcular_metricas(productos)
        actualizar_panel(metricas)
        actualizar_tabla_rentabilidad(metricas)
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
    historial.geometry("850x520")
    historial.configure(bg="#f4f6fb")

    historial.transient(ventana)

    encabezado = tk.Frame(historial, bg="#f4f6fb")
    encabezado.pack(fill="x", padx=25, pady=(20, 10))

    tk.Label(
        encabezado,
        text="Historial de reportes",
        font=("Segoe UI", 19, "bold"),
        bg="#f4f6fb",
        fg="#172033"
    ).pack(anchor="w")

    tk.Label(
        encabezado,
        text="Consulta y abre los reportes PDF generados.",
        font=("Segoe UI", 10),
        bg="#f4f6fb",
        fg="#64748b"
    ).pack(anchor="w", pady=(4, 0))

    contenedor = tk.Frame(historial, bg="white")
    contenedor.pack(fill="both", expand=True, padx=25, pady=15)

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

    tabla.column("archivo", width=420)
    tabla.column("fecha", width=190, anchor="center")
    tabla.column("tamano", width=100, anchor="center")

    scroll = ttk.Scrollbar(
        contenedor,
        orient="vertical",
        command=tabla.yview
    )
    tabla.configure(yscrollcommand=scroll.set)

    tabla.pack(side="left", fill="both", expand=True, padx=(10, 0), pady=10)
    scroll.pack(side="right", fill="y", padx=(0, 10), pady=10)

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

    botones = tk.Frame(historial, bg="#f4f6fb")
    botones.pack(fill="x", padx=25, pady=(0, 20))

    tk.Button(
        botones,
        text="Abrir PDF seleccionado",
        command=abrir_pdf,
        bg="#2563eb",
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
        bg="#e2e8f0",
        fg="#172033",
        font=("Segoe UI", 10),
        relief="flat",
        padx=15,
        pady=9,
        cursor="hand2"
    ).pack(side="left", padx=10)

    cargar_historial()


def abrir_inventario():
    from openpyxl import load_workbook

    ventana_inv = tk.Toplevel(ventana)
    ventana_inv.title("Termicoud | Inventario")
    ventana_inv.geometry("1150x720")
    ventana_inv.minsize(900, 600)
    ventana_inv.configure(bg=FONDO)

    # Cargar Excel
    try:
        if not archivo_seleccionado.exists():
            raise FileNotFoundError("No se encontró el archivo Excel.")

        libro = load_workbook(archivo_seleccionado, data_only=True)
        hoja = libro.active
        encabezados = [celda.value for celda in hoja[1]]

        requeridos = {
            "codigo", "nombre", "categoria",
            "precio_compra", "precio_venta",
            "stock", "min_stock"
        }

        if not requeridos.issubset(set(encabezados)):
            raise ValueError("El Excel no contiene todas las columnas necesarias.")

        productos = []

        for fila in hoja.iter_rows(min_row=2, values_only=True):
            producto = dict(zip(encabezados, fila))

            if producto.get("codigo"):
                productos.append(producto)

        libro.close()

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
        text="Inventario de productos",
        font=("Segoe UI", 23, "bold"),
        fg=TEXTO,
        bg=FONDO
    ).pack(anchor="w", padx=25, pady=(20, 3))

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
            marco_indicadores,
            bg=BLANCO,
            padx=15,
            pady=12,
            highlightthickness=1,
            highlightbackground="#E4EAF3"
        )
        tarjeta.pack(side="left", fill="both", expand=True, padx=(0, 10))

        tk.Label(
            tarjeta,
            text=titulo,
            font=("Segoe UI", 9),
            fg=GRIS,
            bg=BLANCO
        ).pack(anchor="w")

        valor = tk.Label(
            tarjeta,
            text="0",
            font=("Segoe UI", 21, "bold"),
            fg=color,
            bg=BLANCO
        )
        valor.pack(anchor="w", pady=(5, 0))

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
    filtros = tk.Frame(ventana_inv, bg=BLANCO, padx=15, pady=15)
    filtros.pack(fill="x", padx=25, pady=(0, 15))

    tk.Label(
        filtros,
        text="Buscar:",
        font=("Segoe UI", 10, "bold"),
        bg=BLANCO,
        fg=TEXTO
    ).grid(row=0, column=0, padx=(0, 8), sticky="w")

    busqueda = tk.Entry(
        filtros,
        font=("Segoe UI", 10),
        relief="solid",
        bd=1,
        width=25
    )
    busqueda.grid(row=0, column=1, padx=(0, 20), ipady=5)

    tk.Label(
        filtros,
        text="Categoría:",
        font=("Segoe UI", 10, "bold"),
        bg=BLANCO,
        fg=TEXTO
    ).grid(row=0, column=2, padx=(0, 8), sticky="w")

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
    filtro_categoria.grid(row=0, column=3, padx=(0, 20))

    tk.Label(
        filtros,
        text="Estado:",
        font=("Segoe UI", 10, "bold"),
        bg=BLANCO,
        fg=TEXTO
    ).grid(row=0, column=4, padx=(0, 8), sticky="w")

    filtro_estado = ttk.Combobox(
        filtros,
        values=["Todos", "Disponible", "Stock bajo", "Agotado"],
        state="readonly",
        width=15,
        font=("Segoe UI", 10)
    )
    filtro_estado.set("Todos")
    filtro_estado.grid(row=0, column=5)

    # Tabla de productos
    marco_tabla = tk.Frame(ventana_inv, bg=BLANCO)
    marco_tabla.pack(fill="both", expand=True, padx=25, pady=(0, 10))

    columnas = (
        "codigo", "nombre", "categoria",
        "compra", "venta", "stock", "minimo", "estado"
    )

    tabla = ttk.Treeview(
        marco_tabla,
        columns=columnas,
        show="headings"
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
        tabla.column(columna, width=ancho, anchor="center")

    scroll_y = ttk.Scrollbar(
        marco_tabla,
        orient="vertical",
        command=tabla.yview
    )

    scroll_x = ttk.Scrollbar(
        marco_tabla,
        orient="horizontal",
        command=tabla.xview
    )

    tabla.configure(
        yscrollcommand=scroll_y.set,
        xscrollcommand=scroll_x.set
    )

    tabla.grid(row=0, column=0, sticky="nsew")
    scroll_y.grid(row=0, column=1, sticky="ns")
    scroll_x.grid(row=1, column=0, sticky="ew")

    marco_tabla.grid_rowconfigure(0, weight=1)
    marco_tabla.grid_columnconfigure(0, weight=1)

    tabla.tag_configure("bajo", foreground="#D97706")
    tabla.tag_configure("agotado", foreground=ROJO)
    tabla.tag_configure("disponible", foreground=VERDE)

    # Resultados y filtros
    etiqueta_resultados = tk.Label(
        ventana_inv,
        text="",
        font=("Segoe UI", 9),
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

            etiqueta = {
                "Agotado": "agotado",
                "Stock bajo": "bajo",
                "Disponible": "disponible"
            }[estado_producto]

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
    btn_limpiar.grid(row=0, column=6, padx=(15, 0))

    mostrar_productos()


sidebar = tk.Frame(ventana, bg=AZUL_OSCURO, width=230)
sidebar.pack(side="left", fill="y")
sidebar.pack_propagate(False)

logo = tk.Label(
    sidebar,
    text="☁  TERMICOUD",
    font=("Segoe UI", 18, "bold"),
    fg=BLANCO,
    bg=AZUL_OSCURO
)
logo.pack(anchor="w", padx=22, pady=(30, 4))

subtitulo = tk.Label(
    sidebar,
    text="AUTOREPORT",
    font=("Segoe UI", 9, "bold"),
    fg="#7FAEFF",
    bg=AZUL_OSCURO
)
subtitulo.pack(anchor="w", padx=25, pady=(0, 35))


def boton_menu(texto, comando):
    boton = tk.Button(
        sidebar,
        text=texto,
        command=comando,
        font=("Segoe UI", 11),
        fg="#D9E5F7",
        bg=AZUL_OSCURO,
        activebackground=PANEL,
        activeforeground=BLANCO,
        relief="flat",
        bd=0,
        anchor="w",
        padx=25,
        pady=14,
        cursor="hand2"
    )
    boton.pack(fill="x", padx=10, pady=3)


boton_menu("▦   Panel general", cargar_datos)
boton_menu("▣   Inventario", abrir_inventario)
boton_menu("▤   Seleccionar Excel", seleccionar_excel)
boton_menu("▧   Historial de reportes", abrir_historial)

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
    (35, 30),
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
        width=max(event.width - 70, 1)
    )

contenido.bind(
    "<Configure>",
    actualizar_scrollregion
)

canvas_contenido.bind(
    "<Configure>",
    ajustar_ancho_contenido
)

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
descripcion.pack(anchor="w", pady=(5, 25))


# ---------------- ARCHIVO SELECCIONADO ----------------

marco_archivo = tk.Frame(contenido, bg=BLANCO, padx=18, pady=15)
marco_archivo.pack(fill="x", pady=(0, 25))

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
marco_tarjetas.pack(fill="x", pady=(0, 25))

def crear_tarjeta(parent, titulo, valor, color, fila, columna):
    tarjeta = tk.Frame(
        parent,
        bg=BLANCO,
        padx=15,
        pady=18,
        highlightthickness=1,
        highlightbackground="#E4EAF3"
    )

    tarjeta.grid(
        row=fila,
        column=columna,
        sticky="nsew",
        padx=6,
        pady=6
    )

    tk.Label(
        tarjeta,
        text=titulo,
        font=("Segoe UI", 10),
        fg=GRIS,
        bg=BLANCO
    ).pack(anchor="w")

    numero = tk.Label(
        tarjeta,
        text=valor,
        font=("Segoe UI", 19, "bold"),
        fg=color,
        bg=BLANCO
    )
    numero.pack(anchor="w", pady=(12, 0))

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
    padx=25,
    pady=22
)
panel_rentabilidad.pack(fill="x", pady=(0, 20))

tk.Label(
    panel_rentabilidad,
    text="Top 10 productos más rentables",
    font=("Segoe UI", 15, "bold"),
    fg=TEXTO,
    bg=BLANCO
).pack(anchor="w")

tk.Label(
    panel_rentabilidad,
    text="Productos con mayor ganancia potencial según sus existencias.",
    font=("Segoe UI", 10),
    fg=GRIS,
    bg=BLANCO
).pack(anchor="w", pady=(6, 15))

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


# ---------------- ESTADO ----------------

estado = tk.Label(
    contenido,
    text="Preparando panel...",
    font=("Segoe UI", 10),
    fg=GRIS,
    bg=FONDO
)
estado.pack(anchor="w", pady=10)


# ---------------- INICIO ----------------

cargar_datos()

ventana.mainloop()
