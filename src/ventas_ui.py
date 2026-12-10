"""Interfaz de ventas, notas de entrega e historial para Termicoud AutoReport."""
import tkinter as tk
from tkinter import ttk, messagebox
from datetime import datetime
from pathlib import Path
import webbrowser

from ventas import crear_venta, listar_ventas, obtener_venta_detalle, anular_venta, generar_nota_entrega_pdf


def abrir_ventas(parent, ruta, cargar_productos, al_actualizar, colores):
    azul, fondo = colores["azul"], colores["fondo"]
    blanco, texto, gris = colores["blanco"], colores["texto"], colores["gris"]
    verde, rojo, borde = colores["verde"], colores["rojo"], colores["borde"]
    carrito = {}
    registro_en_proceso = False

    ventana = tk.Toplevel(parent)
    ventana.title("Ventas y notas de entrega | Termicoud AutoReport")
    # Ajustar la ventana al área visible para no quedar detrás de la barra de tareas.
    ancho = min(1180, max(900, ventana.winfo_screenwidth() - 60))
    alto = min(700, max(540, ventana.winfo_screenheight() - 120))
    x = max(0, (ventana.winfo_screenwidth() - ancho) // 2)
    y = max(0, (ventana.winfo_screenheight() - alto) // 2)
    ventana.geometry(f"{ancho}x{alto}+{x}+{y}")
    ventana.minsize(900, 540)
    ventana.configure(bg=fondo)

    cabecera = tk.Frame(ventana, bg=fondo)
    cabecera.pack(fill="x", padx=20, pady=(10, 6))
    tk.Label(cabecera, text="OPERACIONES COMERCIALES / PUNTO DE VENTA",
             font=("Segoe UI", 8, "bold"), fg=azul, bg=fondo).pack(anchor="w")
    tk.Label(cabecera, text="Ventas y notas de entrega", font=("Segoe UI", 20, "bold"),
             fg=texto, bg=fondo).pack(anchor="w")
    tk.Label(cabecera, text="Registra ventas, descuenta existencias y genera notas de entrega PDF.",
             font=("Segoe UI", 9), fg=gris, bg=fondo).pack(anchor="w")

    datos_frame = tk.Frame(ventana, bg=blanco, padx=12, pady=7,
                           highlightthickness=1, highlightbackground=borde)
    datos_frame.pack(fill="x", padx=18, pady=(0, 7))
    tk.Label(datos_frame, text="Cliente (opcional)", bg=blanco, fg=gris,
             font=("Segoe UI", 9, "bold")).grid(row=0, column=0, sticky="w")
    cliente = tk.Entry(datos_frame, font=("Segoe UI", 10), relief="solid", bd=1)
    cliente.grid(row=1, column=0, sticky="ew", padx=(0, 16), ipady=5)
    tk.Label(datos_frame, text="Método de pago", bg=blanco, fg=gris,
             font=("Segoe UI", 9, "bold")).grid(row=0, column=1, sticky="w")
    pago = ttk.Combobox(datos_frame, state="readonly", width=22,
                        values=["Efectivo", "Transferencia", "Pago móvil", "Tarjeta", "Otro"])
    pago.set("Efectivo")
    pago.grid(row=1, column=1, sticky="ew")
    tk.Label(datos_frame, text="Modalidad", bg=blanco, fg=gris,
             font=("Segoe UI", 9, "bold")).grid(row=0, column=2, sticky="w", padx=(10, 0))
    modalidad = ttk.Combobox(datos_frame, state="readonly", width=16, values=["Divisas (USD)", "Bolívares (Bs.)"])
    modalidad.set("Divisas (USD)")
    modalidad.grid(row=1, column=2, padx=(10, 0))
    tk.Label(datos_frame, text="Tasa Bs. por USD", bg=blanco, fg=gris,
             font=("Segoe UI", 9, "bold")).grid(row=0, column=3, sticky="w", padx=(10, 0))
    tasa = tk.Entry(datos_frame, width=12, font=("Segoe UI", 10), relief="solid", bd=1)
    tasa.insert(0, "1.00")
    tasa.grid(row=1, column=3, padx=(10, 0), ipady=5)
    datos_frame.grid_columnconfigure(0, weight=1)

    marco = tk.Frame(ventana, bg=fondo)
    marco.pack(fill="both", expand=True, padx=22, pady=(0, 10))
    catalogo_panel = tk.Frame(marco, bg=blanco, padx=11, pady=8,
                              highlightthickness=1, highlightbackground=borde)
    catalogo_panel.pack(side="left", fill="both", expand=True, padx=(0, 8))
    carrito_panel = tk.Frame(marco, bg=blanco, padx=13, pady=12,
                             highlightthickness=1, highlightbackground=borde)
    carrito_panel.pack(side="left", fill="both", expand=True, padx=(8, 0))

    tk.Label(catalogo_panel, text="Productos disponibles", font=("Segoe UI", 12, "bold"),
             bg=blanco, fg=texto).pack(anchor="w", pady=(0, 8))
    selector = ttk.Combobox(catalogo_panel, state="readonly")
    selector.pack(fill="x", pady=(0, 8))
    fila_cantidad = tk.Frame(catalogo_panel, bg=blanco)
    fila_cantidad.pack(fill="x")
    tk.Label(fila_cantidad, text="Cantidad", bg=blanco, fg=gris).pack(side="left")
    cantidad = tk.Spinbox(fila_cantidad, from_=1, to=999999, width=8)
    cantidad.delete(0, "end")
    cantidad.insert(0, "1")
    cantidad.pack(side="left", padx=8)
    tk.Button(fila_cantidad, text="Agregar al carrito", bg=azul, fg=blanco,
              relief="flat", padx=12, pady=7, command=lambda: agregar()).pack(side="right")

    tk.Label(catalogo_panel, text="Stock y precio actualizados desde el inventario.",
             bg=blanco, fg=gris, font=("Segoe UI", 8)).pack(anchor="w", pady=(10, 0))
    tabla_productos = ttk.Treeview(catalogo_panel, columns=("codigo", "nombre", "stock", "precio"),
                                   show="headings", height=7)
    for col, title, width in [("codigo", "Código", 85), ("nombre", "Producto", 150),
                              ("stock", "Stock", 55), ("precio", "Precio", 85)]:
        tabla_productos.heading(col, text=title)
        tabla_productos.column(col, width=width, minwidth=50,
                               anchor="center" if col != "nombre" else "w")
    tabla_productos.pack(fill="both", expand=True, pady=(10, 0))

    tk.Label(carrito_panel, text="Detalle de la venta", font=("Segoe UI", 12, "bold"),
             bg=blanco, fg=texto).pack(anchor="w", pady=(0, 8))
    tabla_carrito = ttk.Treeview(carrito_panel,
        columns=("codigo", "producto", "cantidad", "precio", "descuento", "importe"),
        show="headings", height=12)
    for col, title, width in [("codigo", "Código", 65), ("producto", "Producto", 105),
                              ("cantidad", "Cant.", 42), ("precio", "Precio", 65),
                              ("descuento", "Desc. %", 58), ("importe", "Neto", 70)]:
        tabla_carrito.heading(col, text=title)
        tabla_carrito.column(col, width=width, minwidth=42,
                             anchor="center" if col != "producto" else "w")
    tabla_carrito.pack(fill="both", expand=True)

    acciones_carrito = tk.Frame(carrito_panel, bg=blanco)
    acciones_carrito.pack(fill="x", pady=(8, 0))
    tk.Button(acciones_carrito, text="Quitar seleccionado", command=lambda: quitar(),
              bg="#FFF1F0", fg=rojo, relief="flat", padx=10, pady=6).pack(side="left")
    tk.Button(acciones_carrito, text="Vaciar carrito", command=lambda: vaciar(),
              bg="#EAF1FF", fg=azul, relief="flat", padx=10, pady=6).pack(side="right")

    fila_descuento = tk.Frame(carrito_panel, bg=blanco)
    fila_descuento.pack(fill="x", pady=(8, 0))
    tk.Label(fila_descuento, text="Descuento del producto seleccionado (%)", bg=blanco,
             fg=gris, font=("Segoe UI", 9, "bold")).pack(side="left")
    descuento_producto = tk.Entry(fila_descuento, width=7, font=("Segoe UI", 10), relief="solid", bd=1)
    descuento_producto.insert(0, "0")
    descuento_producto.pack(side="left", padx=8)
    boton_descuento = tk.Button(fila_descuento, text="Aplicar al producto", bg="#EAF1FF",
             fg=azul, relief="flat", padx=10, pady=6, command=lambda: aplicar_descuento_producto())
    boton_descuento.pack(side="right")

    pie = tk.Frame(ventana, bg=blanco, padx=12, pady=7,
                   highlightthickness=1, highlightbackground=borde)
    pie.pack(side="bottom", fill="x", padx=22, pady=(0, 12))
    # Pie compacto en una sola fila: permanece visible incluso con la barra de tareas.
    tk.Label(pie, text="Descuentos por producto", bg=blanco, fg=gris,
             font=("Segoe UI", 9, "bold")).grid(row=0, column=0, sticky="w", padx=(0, 10))

    resumen = tk.Frame(pie, bg=blanco)
    resumen.grid(row=0, column=1, sticky="ew", padx=8)
    subtotal_label = tk.Label(resumen, text="Subtotal: USD 0.00", bg=blanco, fg=gris,
                              font=("Segoe UI", 9))
    subtotal_label.pack(anchor="e")
    descuento_label = tk.Label(resumen, text="Descuento: -USD 0.00", bg=blanco, fg=rojo,
                               font=("Segoe UI", 9, "bold"))
    descuento_label.pack(anchor="e")
    total_label = tk.Label(resumen, text="TOTAL: USD 0.00", bg=blanco, fg=azul,
                           font=("Segoe UI", 13, "bold"))
    total_label.pack(anchor="e")

    tk.Button(pie, text="Historial", command=lambda: abrir_historial(),
              bg="#EAF1FF", fg=azul, relief="flat", padx=9, pady=8).grid(row=0, column=2, padx=4)
    boton_registrar = tk.Button(pie, text="Registrar nota / PDF", command=lambda: confirmar_venta(),
              bg=azul, fg=blanco, relief="flat", padx=11, pady=8,
              font=("Segoe UI", 9, "bold"))
    boton_registrar.grid(row=0, column=3, padx=(4, 0))
    pie.grid_columnconfigure(1, weight=1)

    productos = []
    por_opcion = {}

    def es_divisa():
        return modalidad.get() == "Divisas (USD)"

    def tasa_actual():
        try:
            valor = float(tasa.get().strip().replace(",", ".") or 0)
        except ValueError:
            return 0
        return valor

    def factor_moneda():
        return 1.0 if es_divisa() else tasa_actual()

    def simbolo_moneda():
        return "USD" if es_divisa() else "Bs."

    def moneda(valor):
        return f"{simbolo_moneda()} {float(valor or 0) * factor_moneda():,.2f}"

    def moneda_venta(valor, venta):
        moneda_guardada = venta.get("moneda", "USD")
        factor_guardado = 1 if moneda_guardada == "USD" else float(venta.get("tasa_cambio", 1) or 1)
        simbolo_guardado = "USD" if moneda_guardada == "USD" else "Bs."
        return f"{simbolo_guardado} {float(valor or 0) * factor_guardado:,.2f}"

    def cargar_catalogo():
        nonlocal productos, por_opcion
        productos = [p for p in cargar_productos() if int(float(p.get("stock") or 0)) > 0]
        por_opcion = {}
        opciones = []
        tabla_productos.delete(*tabla_productos.get_children())
        for p in productos:
            codigo = str(p["codigo"])
            opcion = f"{codigo} · {p.get('nombre', codigo)}"
            opciones.append(opcion)
            por_opcion[opcion] = p
            tabla_productos.insert("", "end", iid=codigo,
                values=(codigo, p.get("nombre"), int(p["stock"]), moneda(p.get("precio_venta"))))
        selector.configure(values=opciones)
        if opciones and selector.get() not in por_opcion:
            selector.current(0)
        elif not opciones:
            selector.set("")

    def recalcular():
        subtotal = round(sum(float(p["precio_venta"]) * int(p["cantidad"])
                             for p in carrito.values()), 2)
        rebaja = round(sum(float(p["precio_venta"]) * int(p["cantidad"]) *
                           float(p.get("descuento_porcentaje", 0)) / 100
                           for p in carrito.values()), 2)
        total = round(subtotal - rebaja, 2)
        subtotal_label.config(text=f"Subtotal: {moneda(subtotal)}")
        descuento_label.config(text=f"Descuentos: -{moneda(rebaja)}")
        total_label.config(text=f"TOTAL: {moneda(total)}")
        return subtotal, rebaja, total

    def refrescar_carrito():
        tabla_carrito.delete(*tabla_carrito.get_children())
        for codigo, item in carrito.items():
            tabla_carrito.insert("", "end", iid=codigo,
                values=(codigo, item["nombre"], item["cantidad"],
                        moneda(item["precio_venta"]),
                        f"{item.get('descuento_porcentaje', 0):.1f}%",
                        moneda(item["precio_venta"] * item["cantidad"] *
                               (1 - float(item.get("descuento_porcentaje", 0)) / 100))))
        recalcular()

    def agregar():
        opcion = selector.get()
        if opcion not in por_opcion:
            messagebox.showwarning("Producto", "Selecciona un producto disponible.", parent=ventana)
            return
        try:
            unidades = int(cantidad.get())
            if unidades <= 0:
                raise ValueError
        except ValueError:
            messagebox.showwarning("Cantidad", "Indica una cantidad entera mayor que cero.", parent=ventana)
            return
        p = por_opcion[opcion]
        codigo = str(p["codigo"])
        actual = carrito.get(codigo, {}).get("cantidad", 0)
        if actual + unidades > int(float(p["stock"] or 0)):
            messagebox.showwarning("Stock insuficiente",
                f"Disponible: {int(p['stock'])}. Ya tienes {actual} en el carrito.", parent=ventana)
            return
        if codigo not in carrito:
            carrito[codigo] = {"codigo": codigo, "nombre": p["nombre"],
                               "precio_venta": float(p["precio_venta"]), "cantidad": 0,
                               "descuento_porcentaje": 0.0}
        carrito[codigo]["cantidad"] += unidades
        refrescar_carrito()

    def cargar_descuento_seleccionado(_event=None):
        seleccion = tabla_carrito.selection()
        if seleccion and seleccion[0] in carrito:
            descuento_producto.config(state="normal")
            descuento_producto.delete(0, "end")
            descuento_producto.insert(0, str(carrito[seleccion[0]].get("descuento_porcentaje", 0)))
            descuento_producto.config(state="normal" if es_divisa() else "disabled")

    def aplicar_descuento_producto():
        if not es_divisa():
            messagebox.showinfo("Descuento no disponible",
                "Los descuentos por producto solo se permiten en modalidad Divisas (USD).", parent=ventana)
            return
        seleccion = tabla_carrito.selection()
        if not seleccion:
            messagebox.showinfo("Descuento", "Selecciona un producto del carrito.", parent=ventana)
            return
        try:
            porcentaje = float(descuento_producto.get().strip().replace(",", ".") or 0)
            if porcentaje < 0 or porcentaje > 100:
                raise ValueError
        except ValueError:
            messagebox.showwarning("Descuento inválido", "Indica un porcentaje entre 0 y 100.", parent=ventana)
            return
        carrito[seleccion[0]]["descuento_porcentaje"] = porcentaje
        refrescar_carrito()

    def cambiar_modalidad(_event=None):
        habilitado = "normal" if es_divisa() else "disabled"
        descuento_producto.config(state=habilitado)
        boton_descuento.config(state=habilitado)
        if not es_divisa():
            for item in carrito.values():
                item["descuento_porcentaje"] = 0.0
        refrescar_carrito()

    def quitar():
        seleccion = tabla_carrito.selection()
        if not seleccion:
            messagebox.showinfo("Carrito", "Selecciona una línea para quitar.", parent=ventana)
            return
        carrito.pop(seleccion[0], None)
        refrescar_carrito()

    def vaciar():
        carrito.clear()
        refrescar_carrito()

    def ruta_nota_entrega(venta):
        carpeta = Path(__file__).resolve().parent.parent / "reports" / "notas_entrega"
        carpeta.mkdir(parents=True, exist_ok=True)
        return carpeta / f"{venta['numero']}.pdf"

    def confirmar_venta():
        nonlocal registro_en_proceso
        if registro_en_proceso:
            return
        if not carrito:
            messagebox.showwarning("Venta vacía", "Agrega productos antes de registrar la nota.", parent=ventana)
            return
        subtotal, rebaja, _ = recalcular()
        tasa_valor = tasa_actual() if not es_divisa() else 1.0
        if tasa_valor <= 0:
            messagebox.showwarning("Tasa inválida", "Indica una tasa de cambio mayor que cero.", parent=ventana)
            return
        if not es_divisa() and rebaja > 0:
            messagebox.showwarning("Descuento no permitido", "Los descuentos solo se permiten en modalidad divisas.", parent=ventana)
            return

        registro_en_proceso = True
        boton_registrar.config(state="disabled", text="Registrando...")
        try:
            venta = crear_venta(ruta, cargar_productos(), list(carrito.values()),
                                cliente=cliente.get(), metodo_pago=pago.get(),
                                moneda="USD" if es_divisa() else "BS", tasa_cambio=tasa_valor)
        except Exception as error:
            messagebox.showerror("No se pudo registrar la nota de entrega", str(error), parent=ventana)
            return
        finally:
            # La transacción solo se crea una vez. Evita dobles clics durante el registro.
            registro_en_proceso = False
            boton_registrar.config(state="normal", text="Registrar nota y generar PDF")

        # La nota ya quedó registrada y el stock descontado. Limpiar el carrito
        # antes de generar el PDF evita que un fallo de impresión duplique la operación.
        carrito.clear()
        cliente.delete(0, "end")
        descuento_producto.delete(0, "end")
        descuento_producto.insert(0, "0")
        refrescar_carrito()
        cargar_catalogo()
        al_actualizar()

        try:
            archivo = generar_nota_entrega_pdf(venta, ruta_nota_entrega(venta))
            messagebox.showinfo("Nota de entrega registrada",
                f"Nota: {venta['numero']}\nTotal: {moneda_venta(venta['total'], venta)}\n\nPDF guardado en:\n{archivo}",
                parent=ventana)
        except Exception as error:
            messagebox.showwarning("Nota registrada; PDF pendiente",
                f"La nota {venta['numero']} y la salida de inventario ya quedaron registradas. "
                f"No vuelvas a registrar la venta.\n\nError al generar el PDF: {error}",
                parent=ventana)

    def abrir_historial():
        historial = tk.Toplevel(ventana)
        historial.title("Historial de notas de entrega | Termicoud AutoReport")
        historial.geometry("1040x650")
        historial.minsize(850, 520)
        historial.configure(bg=fondo)
        tk.Label(historial, text="HISTORIAL / NOTAS DE ENTREGA", bg=fondo, fg=azul,
                 font=("Segoe UI", 8, "bold")).pack(anchor="w", padx=22, pady=(18, 4))
        tk.Label(historial, text="Notas de entrega registradas", bg=fondo, fg=texto,
                 font=("Segoe UI", 21, "bold")).pack(anchor="w", padx=22)
        filtros = tk.Frame(historial, bg=blanco, padx=12, pady=10)
        filtros.pack(fill="x", padx=20, pady=12)
        tk.Label(filtros, text="Desde (AAAA-MM-DD)", bg=blanco, fg=gris).grid(row=0, column=0, sticky="w")
        desde = tk.Entry(filtros, width=14)
        desde.grid(row=1, column=0, padx=(0, 10))
        tk.Label(filtros, text="Hasta (AAAA-MM-DD)", bg=blanco, fg=gris).grid(row=0, column=1, sticky="w")
        hasta = tk.Entry(filtros, width=14)
        hasta.grid(row=1, column=1, padx=(0, 10))
        tabla = ttk.Treeview(historial,
            columns=("numero", "fecha", "cliente", "pago", "total", "estado"),
            show="headings", height=8)
        for col, title, width in [("numero", "Nota", 180), ("fecha", "Fecha", 150),
                                  ("cliente", "Cliente", 180), ("pago", "Pago", 110),
                                  ("total", "Total", 110), ("estado", "Estado", 90)]:
            tabla.heading(col, text=title.replace("Factura", "Nota"))
            tabla.column(col, width=width, minwidth=65, anchor="center" if col != "cliente" else "w")
        # Reservar el pie de acciones antes de expandir la tabla evita que
        # los botones queden fuera de la ventana en pantallas con poca altura.
        pie_hist = tk.Frame(historial, bg=fondo)
        pie_hist.pack(side="bottom", fill="x", padx=20, pady=(8, 16))
        tabla.pack(fill="both", expand=True, padx=20, pady=(0, 8))

        def refrescar_historial():
            try:
                registros = listar_ventas(ruta, desde.get().strip() or None,
                                          hasta.get().strip() or None, 10000)
            except Exception as error:
                messagebox.showerror("Filtros", str(error), parent=historial)
                return
            tabla.delete(*tabla.get_children())
            for v in registros:
                tabla.insert("", "end", iid=str(v["id"]),
                    values=(v["numero"], v["creada_en"], v["cliente"] or "Consumidor final",
                            v["metodo_pago"], moneda_venta(v["total"], v), v["estado"]))

        def seleccionada():
            ids = tabla.selection()
            if not ids:
                messagebox.showinfo("Historial", "Selecciona una nota de entrega.", parent=historial)
                return None
            return obtener_venta_detalle(int(ids[0]))

        def abrir_pdf_seleccionado():
            venta = seleccionada()
            if not venta:
                return
            destino = ruta_nota_entrega(venta)
            try:
                generar_nota_entrega_pdf(venta, destino)
                abierto = webbrowser.open(destino.resolve().as_uri())
                if not abierto:
                    messagebox.showinfo(
                        "Nota de entrega generada",
                        f"El PDF se generó correctamente, pero Windows no pudo abrirlo automáticamente.\n\nUbicación:\n{destino}",
                        parent=historial
                    )
            except Exception as error:
                messagebox.showerror("No se pudo abrir la nota", str(error), parent=historial)

        def anular_seleccionada():
            venta = seleccionada()
            if not venta:
                return
            if venta["estado"] != "Emitida":
                messagebox.showinfo("Anulación", "La nota ya está anulada.", parent=historial)
                return
            if not messagebox.askyesno("Confirmar anulación",
                    f"¿Anular la nota {venta['numero']}? Se registrará una entrada de reverso al inventario.",
                    parent=historial):
                return
            try:
                anular_venta(venta["id"])
                refrescar_historial()
                cargar_catalogo()
                al_actualizar()
                messagebox.showinfo("Nota de entrega anulada",
                    "La nota de entrega quedó anulada y las unidades fueron reintegradas al inventario.",
                    parent=historial)
            except Exception as error:
                messagebox.showerror("No se pudo anular", str(error), parent=historial)

        tk.Button(filtros, text="Aplicar filtros", command=refrescar_historial,
                  bg=azul, fg=blanco, relief="flat", padx=12, pady=6).grid(row=1, column=2)
        tk.Button(pie_hist, text="Abrir PDF", command=abrir_pdf_seleccionado,
                  bg="#EAF1FF", fg=azul, relief="flat", padx=12, pady=8).pack(side="left")
        tk.Button(pie_hist, text="Anular nota", command=anular_seleccionada,
                  bg="#FFF1F0", fg=rojo, relief="flat", padx=12, pady=8).pack(side="left", padx=8)
        tk.Button(pie_hist, text="Actualizar", command=refrescar_historial,
                  bg="#EAF1FF", fg=azul, relief="flat", padx=12, pady=8).pack(side="right")
        refrescar_historial()

    modalidad.bind("<<ComboboxSelected>>", cambiar_modalidad)
    tabla_carrito.bind("<<TreeviewSelect>>", cargar_descuento_seleccionado)
    tasa.bind("<KeyRelease>", lambda _e: refrescar_carrito())
    descuento_producto.bind("<Return>", lambda _e: aplicar_descuento_producto())
    cargar_catalogo()
    return ventana
