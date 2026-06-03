import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import pandas as pd
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet
import os
import json
from datetime import datetime

# ── Archivos de datos ──────────────────────────────────────────────
DATA_FILE = "gastos.xlsx"
CONFIG_FILE = "config.json"

CATEGORIAS_DEFAULT = ["Comida", "Transporte", "Entretenimiento"]

def cargar_config():
    if os.path.exists(CONFIG_FILE):
        with open(CONFIG_FILE, "r") as f:
            return json.load(f)
    return {"categorias": CATEGORIAS_DEFAULT.copy()}

def guardar_config(config):
    with open(CONFIG_FILE, "w") as f:
        json.dump(config, f)

def cargar_gastos():
    if os.path.exists(DATA_FILE):
        return pd.read_excel(DATA_FILE)
    return pd.DataFrame(columns=["Fecha", "Categoria", "Descripcion", "Monto"])

def guardar_gastos(df):
    df.to_excel(DATA_FILE, index=False)

# ── Aplicación principal ───────────────────────────────────────────
class AnalizadorGastos:
    def __init__(self, root):
        self.root = root
        self.root.title("💰 Analizador de Gastos")
        self.root.geometry("1000x700")
        self.root.configure(bg="#1e1e2e")

        self.config = cargar_config()
        self.df = cargar_gastos()

        self._build_ui()
        self._actualizar_tabla()

    def _build_ui(self):
        # Título
        tk.Label(self.root, text="💰 Analizador de Gastos Personales",
                 font=("Arial", 20, "bold"), bg="#1e1e2e", fg="#cdd6f4").pack(pady=10)

        # Frame principal
        main = tk.Frame(self.root, bg="#1e1e2e")
        main.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        # Panel izquierdo
        left = tk.Frame(main, bg="#313244", bd=2, relief=tk.GROOVE)
        left.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10), pady=5, ipadx=10, ipady=10)

        tk.Label(left, text="➕ Nuevo Gasto", font=("Arial", 13, "bold"),
                 bg="#313244", fg="#cdd6f4").pack(pady=(10, 5))

        # Fecha
        tk.Label(left, text="Fecha (DD/MM/AAAA):", bg="#313244", fg="#cdd6f4").pack(anchor="w", padx=10)
        self.entry_fecha = tk.Entry(left, width=25)
        self.entry_fecha.insert(0, datetime.now().strftime("%d/%m/%Y"))
        self.entry_fecha.pack(padx=10, pady=3)

        # Categoría
        tk.Label(left, text="Categoría:", bg="#313244", fg="#cdd6f4").pack(anchor="w", padx=10)
        self.combo_cat = ttk.Combobox(left, values=self.config["categorias"], width=22, state="readonly")
        self.combo_cat.current(0)
        self.combo_cat.pack(padx=10, pady=3)

        # Descripción
        tk.Label(left, text="Descripción:", bg="#313244", fg="#cdd6f4").pack(anchor="w", padx=10)
        self.entry_desc = tk.Entry(left, width=25)
        self.entry_desc.pack(padx=10, pady=3)

        # Monto
        tk.Label(left, text="Monto ($):", bg="#313244", fg="#cdd6f4").pack(anchor="w", padx=10)
        self.entry_monto = tk.Entry(left, width=25)
        self.entry_monto.pack(padx=10, pady=3)

        # Botón agregar
        tk.Button(left, text="✅ Agregar Gasto", command=self._agregar_gasto,
                  bg="#a6e3a1", fg="#1e1e2e", font=("Arial", 11, "bold"),
                  relief=tk.FLAT, padx=10, pady=5).pack(pady=10, fill=tk.X, padx=10)

        tk.Frame(left, bg="#585b70", height=2).pack(fill=tk.X, padx=10, pady=5)

        # Gestión de categorías
        tk.Label(left, text="🏷️ Categorías", font=("Arial", 12, "bold"),
                 bg="#313244", fg="#cdd6f4").pack(pady=5)

        self.entry_nueva_cat = tk.Entry(left, width=25)
        self.entry_nueva_cat.pack(padx=10, pady=3)

        tk.Button(left, text="➕ Agregar categoría", command=self._agregar_categoria,
                  bg="#89b4fa", fg="#1e1e2e", relief=tk.FLAT, padx=5, pady=3).pack(fill=tk.X, padx=10, pady=2)
        tk.Button(left, text="✏️ Editar seleccionada", command=self._editar_categoria,
                  bg="#fab387", fg="#1e1e2e", relief=tk.FLAT, padx=5, pady=3).pack(fill=tk.X, padx=10, pady=2)
        tk.Button(left, text="🗑️ Eliminar seleccionada", command=self._eliminar_categoria,
                  bg="#f38ba8", fg="#1e1e2e", relief=tk.FLAT, padx=5, pady=3).pack(fill=tk.X, padx=10, pady=2)

        tk.Frame(left, bg="#585b70", height=2).pack(fill=tk.X, padx=10, pady=5)

        # Exportar PDF
        tk.Button(left, text="📄 Exportar PDF", command=self._exportar_pdf,
                  bg="#cba6f7", fg="#1e1e2e", font=("Arial", 11, "bold"),
                  relief=tk.FLAT, padx=10, pady=5).pack(fill=tk.X, padx=10, pady=5)

        # Panel derecho
        right = tk.Frame(main, bg="#1e1e2e")
        right.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        # Tabs
        self.tabs = ttk.Notebook(right)
        self.tabs.pack(fill=tk.BOTH, expand=True)

        # Tab 1 — Tabla
        tab_tabla = tk.Frame(self.tabs, bg="#1e1e2e")
        self.tabs.add(tab_tabla, text="📋 Gastos")

        # Barra superior de la tabla
        barra_tabla = tk.Frame(tab_tabla, bg="#1e1e2e")
        barra_tabla.pack(fill=tk.X, padx=5, pady=5)

        self.modo_seleccion = False
        self.btn_seleccionar = tk.Button(barra_tabla, text="☑️ Seleccionar",
                                         command=self._toggle_seleccion,
                                         bg="#89b4fa", fg="#1e1e2e", relief=tk.FLAT, padx=10, pady=4)
        self.btn_seleccionar.pack(side=tk.RIGHT)

        self.label_total_sel = tk.Label(barra_tabla, text="",
                                        bg="#1e1e2e", fg="#f9e2af", font=("Arial", 11, "bold"))
        self.label_total_sel.pack(side=tk.LEFT, padx=5)

        # Tabla
        cols = ("Fecha", "Categoría", "Descripción", "Monto")
        self.tree = ttk.Treeview(tab_tabla, columns=cols, show="headings", height=15, selectmode="browse")
        for col in cols:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=150)
        self.tree.pack(fill=tk.BOTH, expand=True, pady=5)
        self.tree.bind("<<TreeviewSelect>>", self._on_select)
        self.tree.bind("<ButtonPress-1>", self._inicio_seleccion)
        self.tree.bind("<B1-Motion>", self._arrastrar_seleccion)
        self.tree.bind("<ButtonRelease-1>", self._fin_seleccion)
        self._canvas_sel = None
        self._sel_start = None

        # Menú de acciones (oculto por defecto)
        self.frame_acciones = tk.Frame(tab_tabla, bg="#313244", pady=5)

        tk.Label(self.frame_acciones, text="Acciones sobre seleccionados:",
                 bg="#313244", fg="#cdd6f4", font=("Arial", 10, "bold")).pack(side=tk.LEFT, padx=10)

        tk.Button(self.frame_acciones, text="🗑️ Eliminar",
                  command=self._eliminar_seleccionados,
                  bg="#f38ba8", fg="#1e1e2e", relief=tk.FLAT, padx=8, pady=3).pack(side=tk.LEFT, padx=5)

        tk.Button(self.frame_acciones, text="📋 Duplicar",
                  command=self._duplicar_seleccionados,
                  bg="#a6e3a1", fg="#1e1e2e", relief=tk.FLAT, padx=8, pady=3).pack(side=tk.LEFT, padx=5)

        tk.Button(self.frame_acciones, text="📁 Mover a categoría",
                  command=self._mover_categoria,
                  bg="#fab387", fg="#1e1e2e", relief=tk.FLAT, padx=8, pady=3).pack(side=tk.LEFT, padx=5)

        tk.Button(self.frame_acciones, text="📄 Exportar PDF",
                  command=self._exportar_seleccion_pdf,
                  bg="#cba6f7", fg="#1e1e2e", relief=tk.FLAT, padx=8, pady=3).pack(side=tk.LEFT, padx=5)

        tk.Button(self.frame_acciones, text="✖ Cancelar",
                  command=self._toggle_seleccion,
                  bg="#585b70", fg="#cdd6f4", relief=tk.FLAT, padx=8, pady=3).pack(side=tk.RIGHT, padx=10)

        # Tab 2 — Gráfico por categoría
        tab_cat = tk.Frame(self.tabs, bg="#1e1e2e")
        self.tabs.add(tab_cat, text="📊 Por Categoría")
        tk.Button(tab_cat, text="🔄 Actualizar gráfico", command=lambda: self._grafico_categoria(tab_cat),
                  bg="#89b4fa", fg="#1e1e2e", relief=tk.FLAT, pady=5).pack(fill=tk.X, padx=5, pady=5)
        self.frame_grafico_cat = tk.Frame(tab_cat, bg="#1e1e2e")
        self.frame_grafico_cat.pack(fill=tk.BOTH, expand=True)

        # Tab 3 — Gráfico por mes
        tab_mes = tk.Frame(self.tabs, bg="#1e1e2e")
        self.tabs.add(tab_mes, text="📅 Por Mes")
        tk.Button(tab_mes, text="🔄 Actualizar gráfico", command=lambda: self._grafico_mes(tab_mes),
                  bg="#89b4fa", fg="#1e1e2e", relief=tk.FLAT, pady=5).pack(fill=tk.X, padx=5, pady=5)
        self.frame_grafico_mes = tk.Frame(tab_mes, bg="#1e1e2e")
        self.frame_grafico_mes.pack(fill=tk.BOTH, expand=True)

        # Tab 4 — Comparar meses
        tab_comp = tk.Frame(self.tabs, bg="#1e1e2e")
        self.tabs.add(tab_comp, text="🔍 Comparar Meses")
        self._build_comparar(tab_comp)

    def _agregar_gasto(self):
        fecha = self.entry_fecha.get()
        cat = self.combo_cat.get()
        desc = self.entry_desc.get()
        monto = self.entry_monto.get()

        if not fecha or not cat or not monto:
            messagebox.showwarning("Campos incompletos", "Completá fecha, categoría y monto.")
            return
        try:
            monto = float(monto)
        except:
            messagebox.showerror("Error", "El monto debe ser un número.")
            return

        nuevo = pd.DataFrame([[fecha, cat, desc, monto]],
                             columns=["Fecha", "Categoria", "Descripcion", "Monto"])
        self.df = pd.concat([self.df, nuevo], ignore_index=True)
        guardar_gastos(self.df)
        self._actualizar_tabla()
        self.entry_desc.delete(0, tk.END)
        self.entry_monto.delete(0, tk.END)

    def _eliminar_gasto(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Atención", "Seleccioná un gasto para eliminar.")
            return
        idx = self.tree.index(selected[0])
        self.df = self.df.drop(index=idx).reset_index(drop=True)
        guardar_gastos(self.df)
        self._actualizar_tabla()

    def _actualizar_tabla(self):
        for row in self.tree.get_children():
            self.tree.delete(row)
        for _, row in self.df.iterrows():
            self.tree.insert("", tk.END, values=(
                row["Fecha"], row["Categoria"],
                row["Descripcion"], f"$ {row['Monto']:,.0f}"
            ))

    def _agregar_categoria(self):
        nueva = self.entry_nueva_cat.get().strip()
        if not nueva:
            return
        if nueva not in self.config["categorias"]:
            self.config["categorias"].append(nueva)
            guardar_config(self.config)
            self.combo_cat["values"] = self.config["categorias"]
            self.entry_nueva_cat.delete(0, tk.END)

    def _editar_categoria(self):
        nueva = self.entry_nueva_cat.get().strip()
        cat_actual = self.combo_cat.get()
        if not nueva or not cat_actual:
            messagebox.showwarning("Atención", "Seleccioná una categoría y escribí el nuevo nombre.")
            return
        idx = self.config["categorias"].index(cat_actual)
        self.config["categorias"][idx] = nueva
        guardar_config(self.config)
        self.combo_cat["values"] = self.config["categorias"]
        self.combo_cat.current(idx)
        self.df.loc[self.df["Categoria"] == cat_actual, "Categoria"] = nueva
        guardar_gastos(self.df)
        self._actualizar_tabla()

    def _eliminar_categoria(self):
        cat = self.combo_cat.get()
        if not cat:
            messagebox.showwarning("Atención", "Seleccioná una categoría para eliminar.")
            return
        if len(self.config["categorias"]) <= 1:
            messagebox.showwarning("Atención", "Debe quedar al menos una categoría.")
            return
        confirmar = messagebox.askyesno("Confirmar", f"¿Eliminar la categoría '{cat}'?")
        if confirmar:
            self.config["categorias"].remove(cat)
            guardar_config(self.config)
            self.combo_cat["values"] = self.config["categorias"]
            self.combo_cat.current(0)

    def _grafico_categoria(self, parent):
        if self.df.empty:
            messagebox.showinfo("Sin datos", "No hay gastos cargados.")
            return
        for w in self.frame_grafico_cat.winfo_children():
            w.destroy()

        datos = self.df.groupby("Categoria")["Monto"].sum()
        total = self.df["Monto"].sum()

        # Frame contenedor
        contenedor = tk.Frame(self.frame_grafico_cat, bg="#1e1e2e")
        contenedor.pack(fill=tk.BOTH, expand=True)

        # Gráfico izquierda
        frame_fig = tk.Frame(contenedor, bg="#1e1e2e")
        frame_fig.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        fig, ax = plt.subplots(figsize=(5, 4), facecolor="#1e1e2e")
        ax.set_facecolor("#313244")
        colores = ["#89b4fa", "#a6e3a1", "#fab387", "#f38ba8", "#cba6f7", "#94e2d5"]
        wedges, texts, autotexts = ax.pie(
            datos.values, labels=None,
            autopct="%1.1f%%", colors=colores[:len(datos)],
            textprops={"color": "white"}, startangle=90
        )
        ax.legend(wedges, datos.index, loc="lower center",
                  bbox_to_anchor=(0.5, -0.15), ncol=3,
                  facecolor="#313244", labelcolor="white", fontsize=9,
                  framealpha=0.8)
        ax.set_title("Gastos por Categoría", color="white", fontsize=13)
        ax.set_ylabel("")
        canvas = FigureCanvasTkAgg(fig, master=frame_fig)
        canvas.draw()
        canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)

        # Panel derecha — resumen
        frame_resumen = tk.Frame(contenedor, bg="#313244", padx=15, pady=15)
        frame_resumen.pack(side=tk.RIGHT, fill=tk.Y, padx=10, pady=10)

        tk.Label(frame_resumen, text="📊 Resumen", font=("Arial", 13, "bold"),
                 bg="#313244", fg="#cdd6f4").pack(pady=(0, 10))

        for i, (cat, monto) in enumerate(datos.items()):
            color = colores[i % len(colores)]
            fila = tk.Frame(frame_resumen, bg="#313244")
            fila.pack(fill=tk.X, pady=3)
            tk.Label(fila, text="●", fg=color, bg="#313244",
                     font=("Arial", 14)).pack(side=tk.LEFT, padx=5)
            tk.Label(fila, text=f"{cat}", fg="#cdd6f4", bg="#313244",
                     font=("Arial", 11), width=14, anchor="w").pack(side=tk.LEFT)
            tk.Label(fila, text=f"$ {monto:,.0f}", fg="#a6e3a1", bg="#313244",
                     font=("Arial", 11, "bold")).pack(side=tk.LEFT, padx=10)
            pct = monto / total * 100
            tk.Label(fila, text=f"({pct:.1f}%)", fg="#585b70", bg="#313244",
                     font=("Arial", 10)).pack(side=tk.LEFT)

        tk.Frame(frame_resumen, bg="#585b70", height=2).pack(fill=tk.X, pady=10)
        tk.Label(frame_resumen, text="TOTAL", fg="#cdd6f4", bg="#313244",
                 font=("Arial", 11, "bold")).pack()
        tk.Label(frame_resumen, text=f"$ {total:,.0f}", fg="#f9e2af", bg="#313244",
                 font=("Arial", 16, "bold")).pack()

    def _grafico_mes(self, parent):
        if self.df.empty:
            messagebox.showinfo("Sin datos", "No hay gastos cargados.")
            return
        for w in self.frame_grafico_mes.winfo_children():
            w.destroy()
        df_copy = self.df.copy()
        df_copy["Mes"] = pd.to_datetime(df_copy["Fecha"], dayfirst=True).dt.strftime("%m/%Y")
        datos = df_copy.groupby("Mes")["Monto"].sum()
        fig, ax = plt.subplots(figsize=(6, 4), facecolor="#1e1e2e")
        ax.set_facecolor("#313244")
        datos.plot.bar(ax=ax, color="#89b4fa", edgecolor="#1e1e2e")
        ax.set_title("Gastos por Mes", color="white", fontsize=13)
        ax.tick_params(colors="white")
        ax.spines["bottom"].set_color("#585b70")
        ax.spines["left"].set_color("#585b70")
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
        canvas = FigureCanvasTkAgg(fig, master=self.frame_grafico_mes)
        canvas.draw()
        canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)

    def _build_comparar(self, parent):
        tk.Label(parent, text="Seleccioná dos meses para comparar:",
                 bg="#1e1e2e", fg="#cdd6f4", font=("Arial", 11)).pack(pady=10)
        frame_sel = tk.Frame(parent, bg="#1e1e2e")
        frame_sel.pack()
        tk.Label(frame_sel, text="Mes 1:", bg="#1e1e2e", fg="#cdd6f4").grid(row=0, column=0, padx=5)
        self.combo_mes1 = ttk.Combobox(frame_sel, width=12)
        self.combo_mes1.grid(row=0, column=1, padx=5)
        tk.Label(frame_sel, text="Mes 2:", bg="#1e1e2e", fg="#cdd6f4").grid(row=0, column=2, padx=5)
        self.combo_mes2 = ttk.Combobox(frame_sel, width=12)
        self.combo_mes2.grid(row=0, column=3, padx=5)
        tk.Button(frame_sel, text="Comparar", command=lambda: self._comparar(parent),
                  bg="#a6e3a1", fg="#1e1e2e", relief=tk.FLAT, padx=10).grid(row=0, column=4, padx=10)
        self.frame_comparar = tk.Frame(parent, bg="#1e1e2e")
        self.frame_comparar.pack(fill=tk.BOTH, expand=True)
        self._actualizar_meses()

    def _actualizar_meses(self):
        if not self.df.empty:
            df_copy = self.df.copy()
            df_copy["Mes"] = pd.to_datetime(df_copy["Fecha"], dayfirst=True).dt.strftime("%m/%Y")
            meses = sorted(df_copy["Mes"].unique().tolist())
            self.combo_mes1["values"] = meses
            self.combo_mes2["values"] = meses

    def _comparar(self, parent):
        mes1 = self.combo_mes1.get()
        mes2 = self.combo_mes2.get()
        if not mes1 or not mes2:
            messagebox.showwarning("Atención", "Seleccioná los dos meses.")
            return
        for w in self.frame_comparar.winfo_children():
            w.destroy()
        df_copy = self.df.copy()
        df_copy["Mes"] = pd.to_datetime(df_copy["Fecha"], dayfirst=True).dt.strftime("%m/%Y")
        d1 = df_copy[df_copy["Mes"] == mes1].groupby("Categoria")["Monto"].sum()
        d2 = df_copy[df_copy["Mes"] == mes2].groupby("Categoria")["Monto"].sum()
        comparacion = pd.DataFrame({mes1: d1, mes2: d2}).fillna(0)
        fig, ax = plt.subplots(figsize=(6, 4), facecolor="#1e1e2e")
        ax.set_facecolor("#313244")
        comparacion.plot.bar(ax=ax, color=["#89b4fa", "#f38ba8"], edgecolor="#1e1e2e")
        ax.set_title(f"Comparación {mes1} vs {mes2}", color="white", fontsize=12)
        ax.tick_params(colors="white")
        ax.legend(facecolor="#313244", labelcolor="white")
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
        canvas = FigureCanvasTkAgg(fig, master=self.frame_comparar)
        canvas.draw()
        canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)

    def _exportar_pdf(self):
        if self.df.empty:
            messagebox.showinfo("Sin datos", "No hay gastos para exportar.")
            return
        path = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                            f"resumen_gastos_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf")
        doc = SimpleDocTemplate(path, pagesize=A4)
        styles = getSampleStyleSheet()
        elements = []
        elements.append(Paragraph("Reporte de Gastos Personales", styles["Title"]))
        elements.append(Paragraph(f"Generado el {datetime.now().strftime('%d/%m/%Y %H:%M')}", styles["Normal"]))
        elements.append(Spacer(1, 20))
        total = self.df["Monto"].sum()
        elements.append(Paragraph(f"<b>Total gastado: $ {total:,.0f}</b>", styles["Normal"]))
        elements.append(Spacer(1, 10))
        data = [["Fecha", "Categoría", "Descripción", "Monto"]]
        for _, row in self.df.iterrows():
            data.append([row["Fecha"], row["Categoria"], row["Descripcion"], f"$ {row['Monto']:,.0f}"])
        tabla = Table(data, colWidths=[80, 100, 200, 80])
        tabla.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#89b4fa")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f5f5f5")]),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ]))
        elements.append(tabla)
        print(f"Intentando guardar en: {path}")
        doc.build(elements)
        messagebox.showinfo("✅ Exportado", f"PDF guardado en:\n{path}")

    def _toggle_seleccion(self):
        self.modo_seleccion = not self.modo_seleccion
        if self.modo_seleccion:
            self.tree.configure(selectmode="extended")
            self.btn_seleccionar.config(text="✔ Seleccionando...", bg="#f9e2af")
            self.frame_acciones.pack(fill=tk.X, padx=5, pady=3)
        else:
            self.tree.configure(selectmode="browse")
            self.tree.selection_remove(self.tree.selection())
            self.btn_seleccionar.config(text="☑️ Seleccionar", bg="#89b4fa")
            self.frame_acciones.pack_forget()
            self.label_total_sel.config(text="")

    def _on_select(self, event):
        if not self.modo_seleccion:
            return
        seleccionados = self.tree.selection()
        if not seleccionados:
            self.label_total_sel.config(text="")
            return
        indices = [self.tree.index(s) for s in seleccionados]
        total = self.df.iloc[indices]["Monto"].sum()
        self.label_total_sel.config(text=f"Seleccionados: {len(seleccionados)} | Total: $ {total:,.0f}")

    def _eliminar_seleccionados(self):
        seleccionados = self.tree.selection()
        if not seleccionados:
            messagebox.showwarning("Atención", "No hay gastos seleccionados.")
            return
        indices = [self.tree.index(s) for s in seleccionados]
        confirmar = messagebox.askyesno("Confirmar", f"¿Eliminar {len(indices)} gasto(s)?")
        if confirmar:
            self.df = self.df.drop(index=indices).reset_index(drop=True)
            guardar_gastos(self.df)
            self._actualizar_tabla()
            self._toggle_seleccion()

    def _duplicar_seleccionados(self):
        seleccionados = self.tree.selection()
        if not seleccionados:
            messagebox.showwarning("Atención", "No hay gastos seleccionados.")
            return
        indices = [self.tree.index(s) for s in seleccionados]
        duplicados = self.df.iloc[indices].copy()
        self.df = pd.concat([self.df, duplicados], ignore_index=True)
        guardar_gastos(self.df)
        self._actualizar_tabla()
        self._toggle_seleccion()
        messagebox.showinfo("✅", f"{len(indices)} gasto(s) duplicados.")

    def _mover_categoria(self):
        seleccionados = self.tree.selection()
        if not seleccionados:
            messagebox.showwarning("Atención", "No hay gastos seleccionados.")
            return
        ventana = tk.Toplevel(self.root)
        ventana.title("Mover a categoría")
        ventana.geometry("300x150")
        ventana.configure(bg="#1e1e2e")
        tk.Label(ventana, text="Seleccioná la nueva categoría:",
                 bg="#1e1e2e", fg="#cdd6f4", font=("Arial", 11)).pack(pady=15)
        combo = ttk.Combobox(ventana, values=self.config["categorias"], state="readonly", width=25)
        combo.current(0)
        combo.pack()
        def confirmar():
            nueva_cat = combo.get()
            indices = [self.tree.index(s) for s in seleccionados]
            self.df.iloc[indices, self.df.columns.get_loc("Categoria")] = nueva_cat
            guardar_gastos(self.df)
            self._actualizar_tabla()
            self._toggle_seleccion()
            ventana.destroy()
            messagebox.showinfo("✅", f"{len(indices)} gasto(s) movidos a '{nueva_cat}'.")
        tk.Button(ventana, text="Confirmar", command=confirmar,
                  bg="#a6e3a1", fg="#1e1e2e", relief=tk.FLAT, padx=15, pady=5).pack(pady=15)

    def _exportar_seleccion_pdf(self):
        seleccionados = self.tree.selection()
        if not seleccionados:
            messagebox.showwarning("Atención", "No hay gastos seleccionados.")
            return
        indices = [self.tree.index(s) for s in seleccionados]
        df_sel = self.df.iloc[indices]
        path = filedialog.asksaveasfilename(defaultextension=".pdf",
                                            filetypes=[("PDF", "*.pdf")],
                                            title="Guardar PDF de selección")
        if not path:
            return
        doc = SimpleDocTemplate(path, pagesize=A4)
        styles = getSampleStyleSheet()
        elements = []
        elements.append(Paragraph("Reporte de Gastos Seleccionados", styles["Title"]))
        elements.append(Paragraph(f"Generado el {datetime.now().strftime('%d/%m/%Y %H:%M')}", styles["Normal"]))
        elements.append(Spacer(1, 20))
        total = df_sel["Monto"].sum()
        elements.append(Paragraph(f"<b>Total seleccionado: $ {total:,.0f}</b>", styles["Normal"]))
        elements.append(Spacer(1, 10))
        data = [["Fecha", "Categoría", "Descripción", "Monto"]]
        for _, row in df_sel.iterrows():
            data.append([row["Fecha"], row["Categoria"], row["Descripcion"], f"$ {row['Monto']:,.0f}"])
        tabla = Table(data, colWidths=[80, 100, 200, 80])
        tabla.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#89b4fa")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f5f5f5")]),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ]))
        elements.append(tabla)
        doc.build(elements)
        messagebox.showinfo("✅ Exportado", f"PDF guardado en:\n{path}")

    def _inicio_seleccion(self, event):
        if not self.modo_seleccion:
            return
        self._sel_start = (event.x, event.y)
        if self._canvas_sel:
            self._canvas_sel.destroy()
            self._canvas_sel = None
        self._rect_id = None
        # Dibujar rectángulo directamente sobre el tree sin canvas
        self._overlay = tk.Toplevel(self.root)
        self._overlay.overrideredirect(True)
        self._overlay.attributes("-alpha", 0.3)
        self._overlay.attributes("-topmost", True)
        self._overlay.configure(bg="#89b4fa")
        # Posición absoluta del tree en pantalla
        tx = self.tree.winfo_rootx() + event.x
        ty = self.tree.winfo_rooty() + event.y
        self._overlay.geometry(f"1x1+{tx}+{ty}")
        self._sel_abs_start = (self.tree.winfo_rootx() + event.x,
                               self.tree.winfo_rooty() + event.y)

    def _arrastrar_seleccion(self, event):
        if not self.modo_seleccion or not self._sel_start:
            return
        x0, y0 = self._sel_start
        x1, y1 = event.x, event.y
        # Mover overlay
        ax0, ay0 = self._sel_abs_start
        ax1 = self.tree.winfo_rootx() + event.x
        ay1 = self.tree.winfo_rooty() + event.y
        rx, ry = min(ax0, ax1), min(ay0, ay1)
        rw, rh = abs(ax1 - ax0), abs(ay1 - ay0)
        self._overlay.geometry(f"{max(rw, 1)}x{max(rh, 1)}+{rx}+{ry}")
        # Seleccionar filas
        self.tree.selection_remove(self.tree.get_children())
        for item in self.tree.get_children():
            bbox = self.tree.bbox(item)
            if bbox:
                iy = bbox[1]
                ih = bbox[3]
                if iy + ih >= min(y0, y1) and iy <= max(y0, y1):
                    self.tree.selection_add(item)

    def _fin_seleccion(self, event):
        if not self.modo_seleccion:
            return
        if hasattr(self, '_overlay') and self._overlay:
            self._overlay.destroy()
            self._overlay = None
        self._sel_start = None
        self._on_select(event)

# ── Main ───────────────────────────────────────────────────────────
if __name__ == "__main__":
    root = tk.Tk()
    app = AnalizadorGastos(root)
    root.mainloop()