"""Interfaz Tkinter para alta, edición y baja lógica de productos."""
import tkinter as tk
from tkinter import ttk, messagebox

from productos import (
    listar_productos, agregar_producto, actualizar_producto,
    cambiar_estado_producto,
)


def abrir_gestion_productos(parent, ruta, cargar_actual, al_actualizar, colores):
    azul = colores["azul"]
    fondo = colores["fondo"]
    blanco = colores["blanco"]
    texto = colores["texto"]
    gris = colores["gris"]
    verde = colores["verde"]
    rojo = colores["rojo"]
    borde = colores["borde"]

    ventana = tk.Toplevel(parent)
    ventana.title("Gestión de productos | Termicoud AutoReport")
    ventana.geometry("1160x740")
    ventana.minsize(940, 600)
    ventana.configure(bg=fondo)

    cabecera = tk.Frame(ventana, bg=fondo)
    cabecera.pack(fill="x", padx=24, pady=(18, 12))
    tk.Label(cabecera, text="CATÁLOGO / ADMINISTRACIÓN", font=("Segoe UI", 8, "bold"),
             fg=azul, bg=fondo).pack(anchor="w")
    tk.Label(cabecera, text="Gestión de productos", font=("Segoe UI", 22, "bold"),
             fg=texto, bg=fondo).pack(anchor="w")
    tk.Label(cabecera,
             text="Registra y actualiza datos comerciales. El stock se controla exclusivamente desde Movimientos.",
             font=("Segoe UI", 9), fg=gris, bg=fondo).pack(anchor="w", pady=(3, 0))

    filtros = tk.Frame(ventana, bg=blanco, padx=14, pady=12,
                       highlightthickness=1, highlightbackground=borde)
    filtros.pack(fill="x", padx=22, pady=(0, 10))
    tk.Label(filtros, text="Buscar por código, nombre o categoría", bg=blanco,
             fg=gris, font=("Segoe UI", 9, "bold")).grid(row=0, column=0, sticky="w")
    busqueda = tk.Entry(filtros, width=38, font=("Segoe UI", 10), relief="solid", bd=1)
    busqueda.grid(row=1, column=0, padx=(0, 14), ipady=5, sticky="w")
    tk.Label(filtros, text="Estado", bg=blanco, fg=gris,
             font=("Segoe UI", 9, "bold")).grid(row=0, column=1, sticky="w")
    estado_filtro = ttk.Combobox(filtros, values=["Todos", "Activos", "Inactivos"],
                                 state="readonly", width=14)
    estado_filtro.set("Activos")
    estado_filtro.grid(row=1, column=1, padx=(0, 12), sticky="w")

    panel = tk.Frame(ventana, bg=blanco, padx=12, pady=12,
                     highlightthickness=1, highlightbackground=borde)
    panel.pack(fill="both", expand=True, padx=22, pady=(0, 12))
    columnas = ("codigo", "nombre", "categoria", "compra", "venta", "stock", "minimo", "estado_stock", "estado_catalogo")
    tabla = ttk.Treeview(panel, columns=columnas, show="headings", height=14)
    titulos = ("Código", "Producto", "Categoría", "Costo", "Precio venta", "Stock", "Stock mín.", "Estado stock", "Catálogo")
    anchos = (95, 190, 125, 85, 95, 65, 75, 105, 90)
    for col, titulo, ancho in zip(columnas, titulos, anchos):
        tabla.heading(col, text=titulo)
        tabla.column(col, width=ancho, minwidth=60, anchor="center" if col not in ("nombre", "categoria") else "w")
    scroll = ttk.Scrollbar(panel, orient="vertical", command=tabla.yview)
    tabla.configure(yscrollcommand=scroll.set)
    tabla.pack(side="left", fill="both", expand=True)
    scroll.pack(side="right", fill="y")
    tabla.tag_configure("inactivo", foreground=gris, background="#F2F4F7")

    pie = tk.Frame(ventana, bg=fondo)
    pie.pack(fill="x", padx=22, pady=(0, 16))
    resultados = tk.Label(pie, text="", bg=fondo, fg=gris, font=("Segoe UI", 9))
    resultados.pack(side="left")

    productos_cache = []

    def refrescar():
        nonlocal productos_cache
        try:
            productos_cache = listar_productos(ruta, incluir_inactivos=True)
            try:
                stock = {str(p.get("codigo")): p.get("stock", 0) for p in cargar_actual()}
            except Exception:
                stock = {}
            termino = busqueda.get().strip().casefold()
            filtro = estado_filtro.get()
            tabla.delete(*tabla.get_children())
            visibles = 0
            for p in productos_cache:
                estado_p = p.get("estado", "Activo")
                if filtro == "Activos" and estado_p == "Inactivo":
                    continue
                if filtro == "Inactivos" and estado_p != "Inactivo":
                    continue
                texto_busqueda = " ".join(str(p.get(k) or "") for k in ("codigo", "nombre", "categoria")).casefold()
                if termino and termino not in texto_busqueda:
                    continue
                codigo = str(p["codigo"])
                es_inactivo = estado_p == "Inactivo"
                stock_actual = int(stock.get(codigo, 0) or 0)
                stock_minimo = int(p["min_stock"])
                estado_stock = ("Agotado" if stock_actual <= 0 else
                                "Stock bajo" if stock_actual <= stock_minimo else "Disponible")
                tabla.insert("", "end", iid=codigo,
                    values=(codigo, p["nombre"], p["categoria"],
                            f'${float(p["precio_compra"]):,.2f}',
                            f'${float(p["precio_venta"]):,.2f}',
                            stock_actual, stock_minimo, estado_stock, estado_p),
                    tags=("inactivo",) if es_inactivo else ())
                visibles += 1
            resultados.config(text=f"Mostrando {visibles} productos · {len(productos_cache)} registrados")
        except Exception as error:
            messagebox.showerror("Gestión de productos", str(error), parent=ventana)

    def seleccionado():
        ids = tabla.selection()
        if not ids:
            messagebox.showinfo("Selecciona un producto", "Selecciona un producto de la tabla.", parent=ventana)
            return None
        return next((p for p in productos_cache if str(p["codigo"]) == ids[0]), None)

    def formulario(producto=None):
        editar = producto is not None
        dialogo = tk.Toplevel(ventana)
        dialogo.title("Editar producto" if editar else "Nuevo producto")
        dialogo.transient(ventana)
        dialogo.grab_set()
        # Ajusta la altura al espacio real de pantalla para que el pie con
        # los botones Guardar/Cancelar nunca quede fuera de la ventana.
        dialogo.update_idletasks()
        alto_disponible = max(560, dialogo.winfo_screenheight() - 100)
        alto_dialogo = min(650, alto_disponible)
        ancho_dialogo = 520
        x = max(0, (dialogo.winfo_screenwidth() - ancho_dialogo) // 2)
        y = max(0, (dialogo.winfo_screenheight() - alto_dialogo) // 2)
        dialogo.geometry(f"{ancho_dialogo}x{alto_dialogo}+{x}+{y}")
        dialogo.resizable(False, False)
        dialogo.configure(bg=fondo)
        tk.Label(dialogo, text="DATOS DEL PRODUCTO", font=("Segoe UI", 9, "bold"),
                 fg=azul, bg=fondo).pack(anchor="w", padx=22, pady=(20, 5))
        tk.Label(dialogo, text="Completa la información comercial", font=("Segoe UI", 16, "bold"),
                 fg=texto, bg=fondo).pack(anchor="w", padx=22, pady=(0, 12))
        cuerpo = tk.Frame(dialogo, bg=blanco, padx=18, pady=16,
                          highlightthickness=1, highlightbackground=borde)
        cuerpo.pack(fill="both", expand=True, padx=20)
        campos = [
            ("codigo", "Código / SKU"), ("nombre", "Nombre"),
            ("categoria", "Categoría"), ("precio_compra", "Costo unitario"),
            ("precio_venta", "Precio de venta"), ("min_stock", "Stock mínimo"),
        ]
        entradas = {}
        for clave, titulo in campos:
            tk.Label(cuerpo, text=titulo, bg=blanco, fg=gris,
                     font=("Segoe UI", 9, "bold")).pack(anchor="w", pady=(5, 3))
            entrada = tk.Entry(cuerpo, font=("Segoe UI", 10), relief="solid", bd=1)
            entrada.pack(fill="x", ipady=5)
            valor = producto.get(clave, "") if editar else ""
            entrada.insert(0, str(valor if valor is not None else ""))
            if editar and clave == "codigo":
                entrada.configure(state="readonly")
            entradas[clave] = entrada

        tk.Label(cuerpo, text="El stock actual no se modifica aquí. Usa el módulo Movimientos.",
                 bg=blanco, fg=gris, font=("Segoe UI", 8), wraplength=420,
                 justify="left").pack(anchor="w", pady=(12, 0))

        def guardar():
            datos = {k: v.get().strip() for k, v in entradas.items()}
            try:
                if editar:
                    actualizar_producto(ruta, producto["codigo"], datos)
                else:
                    agregar_producto(ruta, datos)
                dialogo.destroy()
                refrescar()
                al_actualizar()
                messagebox.showinfo("Producto guardado", "Los datos se guardaron correctamente en el Excel.", parent=ventana)
            except Exception as error:
                messagebox.showerror("No se pudo guardar", str(error), parent=dialogo)

        botones = tk.Frame(dialogo, bg=fondo)
        botones.pack(fill="x", padx=20, pady=14)
        tk.Button(botones, text="Cancelar", command=dialogo.destroy, bg="#EAF1FF",
                  fg=azul, relief="flat", padx=16, pady=9).pack(side="right")
        tk.Button(botones, text="Guardar producto", command=guardar, bg=azul,
                  fg=blanco, relief="flat", padx=16, pady=9,
                  font=("Segoe UI", 9, "bold")).pack(side="right", padx=(0, 8))

    def cambiar_estado():
        p = seleccionado()
        if not p:
            return
        activar = p.get("estado") == "Inactivo"
        accion = "reactivar" if activar else "desactivar"
        if not messagebox.askyesno("Confirmar", f"¿Deseas {accion} el producto {p['codigo']}?", parent=ventana):
            return
        try:
            cambiar_estado_producto(ruta, p["codigo"], activar)
            refrescar()
            al_actualizar()
        except Exception as error:
            messagebox.showerror("No se pudo cambiar el estado", str(error), parent=ventana)

    tk.Button(pie, text="Nuevo producto", command=lambda: formulario(),
              bg=azul, fg=blanco, relief="flat", padx=14, pady=9,
              font=("Segoe UI", 9, "bold")).pack(side="right", padx=(7, 0))
    tk.Button(pie, text="Editar seleccionado", command=lambda: (lambda p: formulario(p) if p else None)(seleccionado()),
              bg="#EAF1FF", fg=azul, relief="flat", padx=14, pady=9).pack(side="right", padx=(7, 0))
    tk.Button(pie, text="Desactivar / Reactivar", command=cambiar_estado,
              bg="#FFF1F0", fg=rojo, relief="flat", padx=14, pady=9).pack(side="right", padx=(7, 0))
    tk.Button(filtros, text="Limpiar", command=lambda: (busqueda.delete(0, "end"), estado_filtro.set("Activos"), refrescar()),
              bg="#EAF1FF", fg=azul, relief="flat", padx=12, pady=6).grid(row=1, column=2)
    busqueda.bind("<KeyRelease>", lambda _e: refrescar())
    estado_filtro.bind("<<ComboboxSelected>>", lambda _e: refrescar())
    refrescar()
    return ventana
