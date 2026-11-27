#!/usr/bin/env python3
"""Rastreador de gastos con interfaz gráfica (tkinter).

Reutiliza la lógica de gastos.py. La base de datos (gastos.db) se guarda
junto al .exe (o junto a este archivo si lo corres con Python).
"""

import sys
import tkinter as tk
from datetime import date
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import gastos

CATEGORIAS = ["comida", "transporte", "servicios", "ocio", "salud", "hogar", "otros"]


def carpeta_datos():
    if getattr(sys, "frozen", False):  # corriendo como .exe
        return Path(sys.executable).parent
    return Path(__file__).parent


def poner_icono(ventana):
    """Ícono de la ventana (funciona tanto con Python como dentro del .exe)."""
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).parent))
    try:
        ventana.iconbitmap(str(base / "icono.ico"))
    except tk.TclError:  # p. ej. Linux/macOS: usa el PNG si existe
        try:
            ventana.iconphoto(True, tk.PhotoImage(file=str(base / "icono.png")))
        except tk.TclError:
            pass


class App(tk.Tk):
    def __init__(self, ruta_db=None):
        super().__init__()
        poner_icono(self)
        self.title("Rastreador de gastos")
        self.geometry("820x560")
        self.minsize(720, 480)
        self.con = gastos.conectar(ruta_db or carpeta_datos() / "gastos.db")
        self.protocol("WM_DELETE_WINDOW", self.cerrar)
        self._construir()
        self.refrescar()

    # ------------------------------------------------------------ interfaz
    def _construir(self):
        form = ttk.LabelFrame(self, text="Nuevo gasto", padding=10)
        form.pack(fill="x", padx=10, pady=(10, 5))

        self.v_monto = tk.StringVar()
        self.v_cat = tk.StringVar()
        self.v_desc = tk.StringVar()
        self.v_fecha = tk.StringVar(value=date.today().isoformat())

        campos = [
            ("Monto", ttk.Entry(form, textvariable=self.v_monto, width=12)),
            ("Categoría", ttk.Combobox(form, textvariable=self.v_cat, values=CATEGORIAS, width=14)),
            ("Descripción", ttk.Entry(form, textvariable=self.v_desc, width=24)),
            ("Fecha (AAAA-MM-DD)", ttk.Entry(form, textvariable=self.v_fecha, width=12)),
        ]
        for i, (etiqueta, widget) in enumerate(campos):
            ttk.Label(form, text=etiqueta).grid(row=0, column=i, sticky="w", padx=4)
            widget.grid(row=1, column=i, padx=4, pady=2, sticky="we")
            if i == 0:
                self.entrada_monto = widget
        ttk.Button(form, text="Agregar", command=self.agregar).grid(row=1, column=4, padx=8)
        form.columnconfigure(2, weight=1)
        self.bind("<Return>", lambda e: self.agregar())

        barra = ttk.Frame(self, padding=(10, 5))
        barra.pack(fill="x")
        ttk.Label(barra, text="Mes (AAAA-MM, vacío = todos):").pack(side="left")
        self.v_mes = tk.StringVar(value=date.today().strftime("%Y-%m"))
        e = ttk.Entry(barra, textvariable=self.v_mes, width=9)
        e.pack(side="left", padx=5)
        e.bind("<KeyRelease>", lambda ev: self.refrescar())
        ttk.Button(barra, text="Todos", command=lambda: (self.v_mes.set(""), self.refrescar())).pack(side="left")
        ttk.Button(barra, text="Exportar…", command=self.exportar).pack(side="right")
        ttk.Button(barra, text="Eliminar seleccionado", command=self.eliminar).pack(side="right", padx=5)

        cuerpo = ttk.PanedWindow(self, orient="horizontal")
        cuerpo.pack(fill="both", expand=True, padx=10, pady=5)

        izq = ttk.Frame(cuerpo)
        cols = ("id", "fecha", "categoria", "monto", "descripcion")
        self.tabla = ttk.Treeview(izq, columns=cols, show="headings", selectmode="browse")
        for c, t, w, a in [
            ("id", "ID", 40, "e"), ("fecha", "Fecha", 85, "w"), ("categoria", "Categoría", 95, "w"),
            ("monto", "Monto", 90, "e"), ("descripcion", "Descripción", 180, "w"),
        ]:
            self.tabla.heading(c, text=t)
            self.tabla.column(c, width=w, anchor=a)
        sb = ttk.Scrollbar(izq, orient="vertical", command=self.tabla.yview)
        self.tabla.configure(yscrollcommand=sb.set)
        self.tabla.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        cuerpo.add(izq, weight=3)

        der = ttk.LabelFrame(cuerpo, text="Resumen por categoría", padding=5)
        self.resumen = ttk.Treeview(der, columns=("cat", "total", "pct"), show="headings", height=8)
        for c, t, w, a in [("cat", "Categoría", 90, "w"), ("total", "Total", 80, "e"), ("pct", "%", 45, "e")]:
            self.resumen.heading(c, text=t)
            self.resumen.column(c, width=w, anchor=a)
        self.resumen.pack(fill="both", expand=True)
        cuerpo.add(der, weight=1)

        self.lbl_total = ttk.Label(self, text="", font=("Segoe UI", 12, "bold"), padding=10)
        self.lbl_total.pack(anchor="e")
        self.entrada_monto.focus()

    # ------------------------------------------------------------ acciones
    def _mes_valido(self):
        mes = self.v_mes.get().strip()
        if not mes:
            return None
        try:
            return gastos.validar_mes(mes)
        except Exception:
            return False  # mes a medio escribir

    def refrescar(self):
        mes = self._mes_valido()
        if mes is False:
            return
        for t in (self.tabla, self.resumen):
            t.delete(*t.get_children())
        filas = gastos.obtener_gastos(self.con, mes=mes)
        for f in filas:
            self.tabla.insert("", "end", iid=str(f["id"]),
                              values=(f["id"], f["fecha"], f["categoria"], gastos.dinero(f["monto"]), f["descripcion"]))
        res = gastos.resumen_por_categoria(self.con, mes=mes)
        total = sum(r["total"] for r in res)
        for r in res:
            self.resumen.insert("", "end", values=(r["categoria"], gastos.dinero(r["total"]), f"{r['total'] / total * 100:.0f}%"))
        self.lbl_total.config(text=f"Total: {gastos.dinero(total)}")

    def agregar(self):
        try:
            monto = gastos.validar_monto(self.v_monto.get().strip())
            fecha = gastos.validar_fecha(self.v_fecha.get().strip())
        except Exception as err:
            messagebox.showerror("Datos inválidos", str(err), parent=self)
            return
        cat = self.v_cat.get().strip()
        if not cat:
            messagebox.showerror("Datos inválidos", "Elige o escribe una categoría.", parent=self)
            return
        gastos.agregar_gasto(self.con, monto, cat, self.v_desc.get(), fecha)
        self.v_monto.set("")
        self.v_desc.set("")
        self.refrescar()
        self.entrada_monto.focus()

    def eliminar(self):
        sel = self.tabla.selection()
        if not sel:
            messagebox.showinfo("Eliminar", "Selecciona un gasto de la tabla.", parent=self)
            return
        if messagebox.askyesno("Eliminar", f"¿Eliminar el gasto #{sel[0]}?", parent=self):
            gastos.eliminar_gasto(self.con, int(sel[0]))
            self.refrescar()

    def exportar(self):
        mes = self._mes_valido()
        if mes is False:
            messagebox.showerror("Mes inválido", "Usa el formato AAAA-MM.", parent=self)
            return
        ruta = filedialog.asksaveasfilename(
            parent=self, defaultextension=".xlsx",
            initialfile=f"gastos_{mes or 'todos'}.xlsx",
            filetypes=[("Excel", "*.xlsx"), ("CSV", "*.csv")],
        )
        if not ruta:
            return
        try:
            gastos.exportar(self.con, ruta, mes)
            messagebox.showinfo("Exportar", f"Archivo guardado:\n{ruta}", parent=self)
        except (RuntimeError, ValueError, OSError) as err:
            messagebox.showerror("Error al exportar", str(err), parent=self)

    def cerrar(self):
        self.con.close()
        self.destroy()


if __name__ == "__main__":
    App().mainloop()
